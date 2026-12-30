import { readFileSync } from "node:fs";
import { homedir } from "node:os";
import { join } from "node:path";
import { CLOUDS, type Cloud } from "./outlook/graphAuth.js";

export class ConfigError extends Error {}

type Env = Record<string, string | undefined>;

export type OutlookConfig =
  | { provider: "graph"; cloud: Cloud; tenantId: string; clientId: string; tokenFile: string }
  | { provider: "ews"; url: string; version: string; auth: "basic" | "bearer"; username?: string; secret: string; mailbox?: string }
  | { provider: "com"; powershell: string };

export type Config = {
  transport: "stdio" | "http";
  http?: { host: string; port: number; secret: string };
  tz: string;
  outlook?: OutlookConfig & { writes: boolean; send: boolean };
  ado?: { collectionUrl: string; pat: string; apiVersion: string; doneStates: string[]; projects?: string[]; writes: boolean };
};

const flag = (v?: string) => v === "1" || v?.toLowerCase() === "true";
const val = (env: Env, k: string) => env[k]?.trim() || undefined;

/** NAME, or the contents of the file named by NAME_FILE (so a secret needn't sit in a config file). */
function secretOf(env: Env, k: string): string | undefined {
  const direct = val(env, k);
  if (direct) return direct;
  const file = val(env, `${k}_FILE`);
  if (!file) return undefined;
  try {
    return readFileSync(file, "utf8").trim() || undefined;
  } catch {
    throw new ConfigError(`${k}_FILE points at ${file}, which can't be read.`);
  }
}

function need(env: Env, k: string, why: string): string {
  const v = val(env, k);
  if (!v) throw new ConfigError(`${k} is required ${why}.`);
  return v;
}

function httpsUrl(env: Env, k: string, allowHttpKey: string): string {
  const raw = val(env, k)!;
  let u: URL;
  try {
    u = new URL(raw);
  } catch {
    throw new ConfigError(`${k} is not a valid URL.`);
  }
  if (u.protocol === "http:" && !flag(env[allowHttpKey])) {
    throw new ConfigError(`${k} uses http, which would send your credentials unencrypted. Use https, or set ${allowHttpKey}=1 if your IT team says this internal link is acceptable.`);
  }
  if (u.protocol !== "https:" && u.protocol !== "http:") throw new ConfigError(`${k} must be an https URL.`);
  if (u.username || u.password) throw new ConfigError(`${k} must not contain a user name or password.`);
  return raw.replace(/\/+$/, "");
}

export function loadConfig(env: Env): Config {
  // Hard stop on Render (Render sets RENDER=true in every service). This server is for the work network only.
  if (env.RENDER) throw new ConfigError("work-hub must not run on Render. It is meant for your work network only.");
  if (!flag(env.WORK_HUB_ENABLED)) throw new ConfigError("work-hub is off. Set WORK_HUB_ENABLED=1 to turn it on.");

  const transport = (val(env, "WORK_HUB_TRANSPORT") ?? "stdio") as Config["transport"];
  if (transport !== "stdio" && transport !== "http") throw new ConfigError("WORK_HUB_TRANSPORT must be stdio or http.");
  let http: Config["http"];
  if (transport === "http") {
    const host = val(env, "WORK_HUB_HOST") ?? "127.0.0.1";
    const loopback = host === "127.0.0.1" || host === "::1" || host === "localhost";
    if (!loopback && !flag(env.WORK_HUB_ALLOW_NONLOCAL)) {
      throw new ConfigError("WORK_HUB_HOST must be 127.0.0.1 (this PC only). Listening on the network needs WORK_HUB_ALLOW_NONLOCAL=1 and TLS in front, which is your IT team's call.");
    }
    const secret = secretOf(env, "WORK_HUB_SECRET") ?? "";
    if (secret.length < 24) throw new ConfigError("WORK_HUB_SECRET must be at least 24 random characters when WORK_HUB_TRANSPORT=http.");
    http = { host, port: Number(val(env, "WORK_HUB_PORT") ?? 3333), secret };
  }

  const tz = val(env, "WORK_HUB_TIMEZONE") ?? Intl.DateTimeFormat().resolvedOptions().timeZone;
  try {
    new Intl.DateTimeFormat("en-US", { timeZone: tz });
  } catch {
    throw new ConfigError(`WORK_HUB_TIMEZONE "${tz}" is not an IANA time zone such as America/New_York.`);
  }

  const cfg: Config = { transport, http, tz };

  const provider = (val(env, "OUTLOOK_PROVIDER") ?? "off").toLowerCase();
  const writes = flag(env.OUTLOOK_ALLOW_WRITES);
  const send = flag(env.OUTLOOK_ALLOW_SEND);
  if (send && !writes) throw new ConfigError("OUTLOOK_ALLOW_SEND=1 also needs OUTLOOK_ALLOW_WRITES=1.");
  if (provider === "graph") {
    const cloud = need(env, "GRAPH_CLOUD", "for OUTLOOK_PROVIDER=graph (global, gcc, gcchigh or dod)") as Cloud;
    if (!(cloud in CLOUDS)) throw new ConfigError("GRAPH_CLOUD must be global, gcc, gcchigh or dod.");
    cfg.outlook = {
      provider,
      cloud,
      tenantId: need(env, "GRAPH_TENANT_ID", "for OUTLOOK_PROVIDER=graph"),
      clientId: need(env, "GRAPH_CLIENT_ID", "for OUTLOOK_PROVIDER=graph (from your IT team's app registration)"),
      tokenFile: val(env, "GRAPH_TOKEN_FILE") ?? join(homedir(), ".work-hub", "graph-token.json"),
      writes,
      send,
    };
  } else if (provider === "ews") {
    need(env, "EWS_URL", "for OUTLOOK_PROVIDER=ews (e.g. https://mail.example.local/EWS/Exchange.asmx)");
    const url = httpsUrl(env, "EWS_URL", "EWS_ALLOW_HTTP");
    const auth = (val(env, "EWS_AUTH") ?? "basic").toLowerCase();
    if (auth !== "basic" && auth !== "bearer") throw new ConfigError("EWS_AUTH must be basic or bearer. For Windows-only sign-in (NTLM/Kerberos) use OUTLOOK_PROVIDER=com.");
    const username = auth === "basic" ? need(env, "EWS_USERNAME", "for EWS_AUTH=basic") : undefined;
    const secret = auth === "basic" ? secretOf(env, "EWS_PASSWORD") : secretOf(env, "EWS_TOKEN");
    if (!secret) throw new ConfigError(auth === "basic" ? "EWS_PASSWORD or EWS_PASSWORD_FILE is required for EWS_AUTH=basic." : "EWS_TOKEN or EWS_TOKEN_FILE is required for EWS_AUTH=bearer.");
    cfg.outlook = {
      provider,
      url,
      version: val(env, "EWS_VERSION") ?? "Exchange2013_SP1",
      auth,
      username,
      secret,
      mailbox: val(env, "EWS_MAILBOX") ?? (username?.includes("@") ? username : undefined),
      writes,
      send,
    };
  } else if (provider === "com") {
    cfg.outlook = { provider, powershell: val(env, "OUTLOOK_POWERSHELL") ?? "powershell.exe", writes, send };
  } else if (provider !== "off") {
    throw new ConfigError("OUTLOOK_PROVIDER must be graph, ews, com or off.");
  }

  if (val(env, "ADO_COLLECTION_URL")) {
    const pat = secretOf(env, "ADO_PAT");
    if (!pat) throw new ConfigError("ADO_PAT or ADO_PAT_FILE is required when ADO_COLLECTION_URL is set.");
    cfg.ado = {
      collectionUrl: httpsUrl(env, "ADO_COLLECTION_URL", "ADO_ALLOW_HTTP"),
      pat,
      apiVersion: val(env, "ADO_API_VERSION") ?? "6.0",
      doneStates: (val(env, "ADO_DONE_STATES") ?? "Closed,Done,Removed,Completed,Cut")
        .split(",")
        .map((s) => s.trim())
        .filter(Boolean),
      projects: val(env, "ADO_PROJECTS")?.split(",").map((s) => s.trim()).filter(Boolean),
      writes: flag(env.ADO_ALLOW_WRITES),
    };
  }

  if (!cfg.outlook && !cfg.ado) {
    throw new ConfigError("Nothing is turned on. Set OUTLOOK_PROVIDER and/or ADO_COLLECTION_URL (see work-hub/README.md).");
  }
  return cfg;
}

/** A one-line summary for the log. Never includes secrets or hostnames. */
export function describe(cfg: Config): string {
  const o = cfg.outlook ? `${cfg.outlook.provider}${cfg.outlook.writes ? "+writes" : " read-only"}${cfg.outlook.send ? "+send" : ""}` : "off";
  const a = cfg.ado ? `on (api ${cfg.ado.apiVersion}${cfg.ado.writes ? ", writes" : ", read-only"})` : "off";
  return `work-hub: transport ${cfg.transport}; Outlook ${o}; Azure DevOps ${a}; time zone ${cfg.tz}`;
}
