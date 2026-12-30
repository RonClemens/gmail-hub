import assert from "node:assert/strict";
import { loadConfig } from "../src/config.js";

const base = { WORK_HUB_ENABLED: "1", WORK_HUB_TIMEZONE: "America/New_York" };
const ado = { ADO_COLLECTION_URL: "https://ado.example.local/tfs/DefaultCollection", ADO_PAT: "p" };

assert.throws(() => loadConfig({ ...base, ...ado, RENDER: "true" }), /must not run on Render/);
assert.throws(() => loadConfig({ ...ado }), /WORK_HUB_ENABLED=1/);
assert.throws(() => loadConfig({ ...base }), /Nothing is turned on/);

// Outlook stays off unless chosen; ADO and Outlook writes stay off unless set.
const c = loadConfig({ ...base, ...ado });
assert.equal(c.outlook, undefined);
assert.equal(c.ado?.writes, false);
assert.equal(c.ado?.apiVersion, "6.0");
assert.equal(c.transport, "stdio");

assert.throws(() => loadConfig({ ...base, ADO_COLLECTION_URL: "http://ado.example.local/tfs/DefaultCollection", ADO_PAT: "p" }), /http/);
assert.ok(loadConfig({ ...base, ADO_COLLECTION_URL: "http://ado.example.local/tfs/DefaultCollection", ADO_PAT: "p", ADO_ALLOW_HTTP: "1" }).ado);
assert.throws(() => loadConfig({ ...base, ADO_COLLECTION_URL: "https://u:p@ado.example.local/tfs/C", ADO_PAT: "p" }), /user name or password/);
assert.throws(() => loadConfig({ ...base, ADO_COLLECTION_URL: "https://ado.example.local/tfs/C" }), /ADO_PAT/);

assert.throws(() => loadConfig({ ...base, OUTLOOK_PROVIDER: "graph" }), /GRAPH_CLOUD/);
assert.throws(() => loadConfig({ ...base, OUTLOOK_PROVIDER: "graph", GRAPH_CLOUD: "moon", GRAPH_TENANT_ID: "t", GRAPH_CLIENT_ID: "c" }), /GRAPH_CLOUD must/);
const g = loadConfig({ ...base, OUTLOOK_PROVIDER: "graph", GRAPH_CLOUD: "gcchigh", GRAPH_TENANT_ID: "t", GRAPH_CLIENT_ID: "c" });
assert.equal(g.outlook?.provider, "graph");
assert.equal(g.outlook?.writes, false);
assert.equal(g.outlook?.send, false);
assert.throws(() => loadConfig({ ...base, OUTLOOK_PROVIDER: "com", OUTLOOK_ALLOW_SEND: "1" }), /also needs OUTLOOK_ALLOW_WRITES/);

assert.throws(() => loadConfig({ ...base, OUTLOOK_PROVIDER: "ews", EWS_URL: "https://mail.example.local/EWS/Exchange.asmx", EWS_USERNAME: "u" }), /EWS_PASSWORD/);
assert.throws(() => loadConfig({ ...base, OUTLOOK_PROVIDER: "ews", EWS_URL: "https://m/EWS/Exchange.asmx", EWS_AUTH: "ntlm" }), /OUTLOOK_PROVIDER=com/);

// HTTP transport: loopback only and a long secret.
assert.throws(() => loadConfig({ ...base, ...ado, WORK_HUB_TRANSPORT: "http", WORK_HUB_SECRET: "x".repeat(30), WORK_HUB_HOST: "0.0.0.0" }), /127\.0\.0\.1/);
assert.throws(() => loadConfig({ ...base, ...ado, WORK_HUB_TRANSPORT: "http", WORK_HUB_SECRET: "short" }), /24/);
assert.equal(loadConfig({ ...base, ...ado, WORK_HUB_TRANSPORT: "http", WORK_HUB_SECRET: "x".repeat(30) }).http?.host, "127.0.0.1");

assert.throws(() => loadConfig({ ...base, ...ado, WORK_HUB_TIMEZONE: "Eastern Standard Time" }), /IANA/);
assert.throws(() => loadConfig({ ...base, ADO_COLLECTION_URL: "https://a/b", ADO_PAT_FILE: "/nonexistent/pat" }), /can't be read/);
console.log("config ok");
