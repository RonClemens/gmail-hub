import assert from "node:assert/strict";
import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { InMemoryTransport } from "@modelcontextprotocol/sdk/inMemory.js";
import { registerTools } from "../src/tools.js";
import type { Account, Clients } from "../src/accounts.js";

// Two accounts. "a" has two separate events with the same title and time (an old one and its replacement)
// plus an invite that also appears on "b" (same iCalUID).
const accounts: Account[] = [
  { alias: "a", email: "a@x.com", refreshToken: "r" },
  { alias: "b", email: "b@x.com", refreshToken: "r" },
];
const t = { start: { dateTime: "2026-12-30T06:00:00-05:00" }, end: { dateTime: "2026-12-30T08:00:00-05:00" } };
const items: Record<string, any[]> = {
  a: [
    { id: "old", iCalUID: "old@google.com", summary: "Block", ...t },
    { id: "new", iCalUID: "new@google.com", summary: "Block", ...t },
    { id: "inv", iCalUID: "inv@google.com", summary: "Invite", start: { dateTime: "2026-12-30T09:00:00-05:00" }, end: { dateTime: "2026-12-30T10:00:00-05:00" } },
  ],
  b: [
    { id: "inv", iCalUID: "inv@google.com", summary: "Invite", start: { dateTime: "2026-12-30T09:00:00-05:00" }, end: { dateTime: "2026-12-30T10:00:00-05:00" } },
  ],
};
const fake = (acc: Account): Clients => ({
  account: acc,
  gmail: {} as any,
  calendar: {
    calendarList: { list: async () => ({ data: { items: [{ id: "primary", summary: acc.email }] } }) },
    events: { list: async () => ({ data: { items: items[acc.alias] } }) },
  } as any,
});

const server = new McpServer({ name: "t", version: "0" });
registerTools(server, accounts, fake);
const [ct, st] = InMemoryTransport.createLinkedPair();
const client = new Client({ name: "c", version: "0" });
await Promise.all([server.connect(st), client.connect(ct)]);
const r: any = await client.callTool({ name: "agenda", arguments: { days: 7 } });
const data = JSON.parse(r.content[0].text);
const ids = data.events.map((e: any) => e.eventId).sort();
assert.deepEqual(ids, ["inv", "new", "old"]); // same-title events both kept, shared invite once
assert.equal("dedupeKey" in data.events[0], false);
console.log("agenda dedupe ok\nALL OK");
process.exit(0);
