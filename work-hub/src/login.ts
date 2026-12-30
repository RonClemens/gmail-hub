import { ConfigError, loadConfig } from "./config.js";
import { graphAuthFor } from "./providers.js";

// One-time Outlook (Microsoft Graph) sign-in. Run with the same environment as the server: `npm run login`.
try {
  const cfg = loadConfig(process.env);
  const auth = graphAuthFor(cfg);
  await auth.deviceLogin((msg) => console.log(msg));
  const who = await fetchName(await auth.token(), cfg);
  console.log(`Signed in${who ? ` as ${who}` : ""}. The token is saved for this Windows/Linux user only; you can close this window.`);
} catch (e) {
  console.error(e instanceof ConfigError ? e.message : e instanceof Error ? e.message : e);
  process.exit(1);
}

async function fetchName(token: string, cfg: ReturnType<typeof loadConfig>) {
  if (cfg.outlook?.provider !== "graph") return undefined;
  const { CLOUDS } = await import("./outlook/graphAuth.js");
  const r = await fetch(`${CLOUDS[cfg.outlook.cloud].graph}/v1.0/me?$select=displayName,mail`, { headers: { Authorization: `Bearer ${token}` } });
  const j: any = await r.json().catch(() => ({}));
  return j.mail ?? j.displayName;
}
