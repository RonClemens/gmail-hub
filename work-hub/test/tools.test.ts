import assert from "node:assert/strict";
import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { InMemoryTransport } from "@modelcontextprotocol/sdk/inMemory.js";
import { registerWorkTools, type WorkDeps } from "../src/tools.js";
import type { OutlookProvider } from "../src/outlook/types.js";

const outlook: OutlookProvider = {
  kind: "graph",
  whoami: async () => ({ mailbox: "me@example.local" }),
  unread: async () => [{ id: "m1", from: "a", subject: "s", received: "r" }],
  search: async () => [],
  getMessage: async () => ({ id: "m1", from: "a", subject: "s", received: "r", to: "", cc: "", body: "x".repeat(1000) }),
  agenda: async () => ({ events: [], errors: [] }),
  getEvent: async () => ({ eventId: "e", title: "t", start: "s", end: "e", allDay: false }),
  createDraft: async () => ({ id: "d" }),
  send: async () => ({ sent: true }),
  createEvent: async () => ({ id: "n" }),
};
const ado: any = {
  changedSince: async () => [{ id: 1, title: "Task" }],
  pullRequests: async () => { throw new Error("server down"); },
  me: async () => ({ name: "Ron" }),
};

async function connect(d: WorkDeps) {
  const server = new McpServer({ name: "t", version: "0" });
  registerWorkTools(server, d);
  const [ct, st] = InMemoryTransport.createLinkedPair();
  const client = new Client({ name: "c", version: "0" });
  await Promise.all([server.connect(st), client.connect(ct)]);
  return client;
}
const names = async (c: Client) => (await c.listTools()).tools.map((t) => t.name).sort();

// Read-only by default: no write tools exist at all.
const ro = await connect({ outlook, ado });
const roNames = await names(ro);
for (const w of ["create_draft", "create_event", "send_mail", "ado_add_comment", "ado_update_work_item"]) assert.ok(!roNames.includes(w), `${w} absent`);
assert.ok(roNames.includes("digest") && roNames.includes("agenda") && roNames.includes("ado_my_work"));

// Writes on, send still off.
const rw = await names(await connect({ outlook, ado, outlookWrites: true, adoWrites: true }));
assert.ok(rw.includes("create_draft") && rw.includes("ado_update_work_item") && !rw.includes("send_mail"));
assert.ok((await names(await connect({ outlook, outlookWrites: true, outlookSend: true }))).includes("send_mail"));

// Only Azure DevOps on: no mail tools.
const adoOnly = await names(await connect({ ado }));
assert.ok(!adoOnly.includes("search_mail") && adoOnly.includes("digest"));

// Digest: one failing source doesn't hide the others.
const r: any = await ro.callTool({ name: "digest", arguments: { sinceHours: 24 } });
const d = JSON.parse(r.content[0].text);
assert.equal(d.mail.length, 1);
assert.equal(d.workItems.length, 1);
assert.deepEqual(d.errors, [{ source: "pull requests", error: "server down" }]);

// Long bodies come back in parts, like gmail-hub.
const g: any = await ro.callTool({ name: "get_message", arguments: { id: "m1", maxChars: 500 } });
assert.match(JSON.parse(g.content[0].text).body, /truncated: showing characters 0-500 of 1000; call again with offset=500/);
console.log("tools ok");
