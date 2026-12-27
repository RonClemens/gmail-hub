import express from "express";
import { randomBytes, timingSafeEqual } from "node:crypto";
import { google } from "googleapis";
import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { StreamableHTTPServerTransport } from "@modelcontextprotocol/sdk/server/streamableHttp.js";
import { DRIVE_SCOPE, SCOPES, clientsFor, loadAccounts, oauthClient, pick } from "./accounts.js";
import { registerTools } from "./tools.js";
import { Nextcloud, loadNextcloudConfig } from "./nextcloud.js";
import { registerNextcloudTools } from "./ncTools.js";
import { DriveStore } from "./driveStore.js";
import { registerStoreTools } from "./storeTools.js";

const secret = process.env.MCP_SECRET ?? "";
if (secret.length < 24) {
  console.error("MCP_SECRET must be set to a random string of at least 24 characters.");
  process.exit(1);
}
const baseUrl = (process.env.BASE_URL ?? "").replace(/\/$/, "");
const accounts = loadAccounts();
const ncConfig = loadNextcloudConfig();
const nextcloud = ncConfig ? new Nextcloud(ncConfig) : undefined;

// Google Drive filing (drive_* tools): FILING_DRIVE_ACCOUNT names the account whose Drive holds the filing tree.
// That account must have been authorized with /auth?alias=NAME&drive=1.
const driveAlias = process.env.FILING_DRIVE_ACCOUNT?.trim();
const driveRoot = process.env.FILING_DRIVE_ROOT?.trim() || "Filing";
if (driveAlias) pick(accounts, [driveAlias]); // fail fast on a typo
const driveStoreFor = () => {
  const acc = pick(accounts, [driveAlias!])[0];
  const c = clientsFor(acc);
  return new DriveStore({ drive: c.drive!, rootName: driveRoot, label: `Google Drive (${acc.alias})`, token: c.accessToken });
};

const safeEqual = (a: string, b: string) => {
  const x = Buffer.from(a);
  const y = Buffer.from(b);
  return x.length === y.length && timingSafeEqual(x, y);
};
const esc = (s: string) =>
  s.replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[c]!);

const app = express();
app.disable("x-powered-by");
app.use(express.json({ limit: "1mb" }));

app.get("/healthz", (_req, res) => void res.send("ok"));

// ---- MCP endpoint (stateless streamable HTTP), guarded by the secret path segment ----
app.post("/:secret/mcp", async (req, res) => {
  if (!safeEqual(req.params.secret, secret)) return void res.status(404).end();
  const server = new McpServer({ name: "gmail-hub", version: "0.1.0" });
  registerTools(server, accounts, clientsFor);
  if (nextcloud) registerNextcloudTools(server, nextcloud, accounts, clientsFor);
  if (driveAlias) registerStoreTools(server, driveStoreFor(), "drive", accounts, clientsFor);
  const transport = new StreamableHTTPServerTransport({ sessionIdGenerator: undefined });
  res.on("close", () => {
    transport.close();
    server.close();
  });
  try {
    await server.connect(transport);
    await transport.handleRequest(req, res, req.body);
  } catch (e) {
    console.error("mcp error", e instanceof Error ? e.message : e);
    if (!res.headersSent) res.status(500).json({ error: "internal error" });
  }
});
app.all("/:secret/mcp", (req, res) => {
  if (!safeEqual(req.params.secret, secret)) return void res.status(404).end();
  res.status(405).set("Allow", "POST").end();
});

// ---- One-time account authorization (works from a phone browser) ----
const pending = new Map<string, { alias: string; expires: number }>();

app.get("/:secret/auth", (req, res) => {
  if (!safeEqual(req.params.secret, secret)) return void res.status(404).end();
  if (!baseUrl) return void res.status(500).send("Set BASE_URL to this service's public https URL.");
  const alias = String(req.query.alias ?? "").trim();
  if (!/^[A-Za-z0-9_-]{1,32}$/.test(alias)) {
    return void res
      .status(400)
      .send("Use /auth?alias=NAME (letters, digits, - or _), e.g. ?alias=main");
  }
  const withDrive = req.query.drive === "1";
  const state = randomBytes(24).toString("hex");
  pending.set(state, { alias, expires: Date.now() + 10 * 60_000 });
  const url = oauthClient(`${baseUrl}/oauth/callback`).generateAuthUrl({
    access_type: "offline",
    prompt: "consent select_account",
    scope: withDrive ? [...SCOPES, DRIVE_SCOPE] : SCOPES,
    state,
  });
  res.redirect(url);
});

app.get("/oauth/callback", async (req, res) => {
  const state = String(req.query.state ?? "");
  const entry = pending.get(state);
  pending.delete(state);
  if (!entry || entry.expires < Date.now()) return void res.status(400).send("Expired or unknown request. Start again.");
  try {
    const client = oauthClient(`${baseUrl}/oauth/callback`);
    const { tokens } = await client.getToken(String(req.query.code ?? ""));
    if (!tokens.refresh_token) {
      return void res
        .status(400)
        .send("Google returned no refresh token. Remove this app at myaccount.google.com/permissions and try again.");
    }
    client.setCredentials(tokens);
    const profile = await google.gmail({ version: "v1", auth: client }).users.getProfile({ userId: "me" });
    const entryJson = JSON.stringify({
      alias: entry.alias,
      email: profile.data.emailAddress,
      refreshToken: tokens.refresh_token,
    });
    res
      .set("Cache-Control", "no-store")
      .type("html")
      .send(
        `<!doctype html><meta name=viewport content="width=device-width,initial-scale=1"><body style="font-family:sans-serif;padding:16px">` +
          `<h3>Authorized ${esc(profile.data.emailAddress ?? "")}</h3>` +
          `<p>Add this object to the JSON array in the <b>GMAIL_HUB_ACCOUNTS</b> env var on Render. It contains a secret; don't share it.</p>` +
          `<textarea readonly rows=8 style="width:100%" onclick="this.select()">${esc(entryJson)}</textarea>` +
          `<p>Then close this page.</p></body>`,
      );
  } catch (e) {
    console.error("oauth callback failed", e instanceof Error ? e.message : e);
    res.status(500).send("Authorization failed. Check the server logs.");
  }
});

const port = Number(process.env.PORT ?? 3000);
app.listen(port, () => {
  console.log(
    `gmail-hub listening on ${port}; ${accounts.length} account(s) configured; Nextcloud ${nextcloud ? "on" : "off"}; Drive filing ${driveAlias ? `on (${driveAlias}/${driveRoot})` : "off"}`,
  );
});
