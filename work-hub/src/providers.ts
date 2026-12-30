import { AdoClient } from "./ado.js";
import type { Config } from "./config.js";
import { ComOutlook, runPowerShell } from "./outlook/com.js";
import { EwsOutlook } from "./outlook/ews.js";
import { GraphOutlook } from "./outlook/graph.js";
import { CLOUDS, GraphAuth, graphScopes } from "./outlook/graphAuth.js";
import type { OutlookProvider } from "./outlook/types.js";

export function graphAuthFor(cfg: Config) {
  const o = cfg.outlook;
  if (o?.provider !== "graph") throw new Error("Set OUTLOOK_PROVIDER=graph (with GRAPH_CLOUD, GRAPH_TENANT_ID, GRAPH_CLIENT_ID) before signing in.");
  return new GraphAuth({
    cloud: o.cloud,
    tenantId: o.tenantId,
    clientId: o.clientId,
    scopes: graphScopes(o.cloud, o.writes, o.send),
    cacheFile: o.tokenFile,
  });
}

export function buildProviders(cfg: Config): { outlook?: OutlookProvider; ado?: AdoClient } {
  let outlook: OutlookProvider | undefined;
  const o = cfg.outlook;
  if (o?.provider === "graph") {
    const auth = graphAuthFor(cfg);
    outlook = new GraphOutlook({ graphBase: CLOUDS[o.cloud].graph, token: () => auth.token(), tz: cfg.tz });
  } else if (o?.provider === "ews") {
    const header = o.auth === "basic" ? `Basic ${Buffer.from(`${o.username}:${o.secret}`).toString("base64")}` : `Bearer ${o.secret}`;
    outlook = new EwsOutlook({ url: o.url, version: o.version, tz: cfg.tz, mailbox: o.mailbox, authHeader: async () => header });
  } else if (o?.provider === "com") {
    outlook = new ComOutlook({ tz: cfg.tz, run: runPowerShell(o.powershell) });
  }
  const ado = cfg.ado ? new AdoClient(cfg.ado) : undefined;
  return { outlook, ado };
}
