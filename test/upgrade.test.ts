import assert from "node:assert/strict";
import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { InMemoryTransport } from "@modelcontextprotocol/sdk/inMemory.js";
import { registerTools } from "../src/tools.js";
import type { Account, Clients } from "../src/accounts.js";

const accounts: Account[] = [{ alias: "a", email: "a@x.com", refreshToken: "r" }];
const batch: any[] = [];
const hdr = (n: string, v: string) => ({ name: n, value: v });

// 1200 messages across 3 pages of up to 500; senders cycle snapfish x2, bank x1.
const all = Array.from({ length: 1200 }, (_, i) => ({ id: `m${i}` }));
const fake = (a: Account): Clients => ({
  account: a,
  gmail: {
    users: {
      messages: {
        list: async ({ maxResults = 100, pageToken }: any) => {
          const start = pageToken ? Number(pageToken) : 0;
          const slice = all.slice(start, start + maxResults);
          const next = start + maxResults < all.length ? String(start + maxResults) : undefined;
          return { data: { messages: slice, nextPageToken: next, resultSizeEstimate: 1180 } };
        },
        get: async ({ id }: any) => {
          const n = Number(id.slice(1));
          const from = n % 3 === 2 ? "Bank <alerts@bank.com>" : "Snapfish <deals@snapfish.com>";
          return { data: { id, threadId: "t" + n, internalDate: String(n), labelIds: [], snippet: "s",
            payload: { headers: [hdr("From", from), hdr("Subject", "Sub " + n), hdr("Date", "d")] } } };
        },
        batchModify: async (x: any) => { batch.push(x.requestBody); return {}; },
      },
    },
  } as any,
  calendar: {} as any,
});

const server = new McpServer({ name: "t", version: "0" });
registerTools(server, accounts, fake);
const [ct, st] = InMemoryTransport.createLinkedPair();
const client = new Client({ name: "c", version: "0" });
await Promise.all([server.connect(st), client.connect(ct)]);
const call = async (name: string, args: any = {}) => {
  const r: any = await client.callTool({ name, arguments: args });
  const text = r.content[0].text as string;
  return { isError: r.isError, text, data: r.isError ? null : JSON.parse(text) };
};

// paging + estimate
let r = await call("search_mail", { query: "x", maxPerAccount: 50 });
assert.equal(r.data.messages.length, 50);
assert.equal(r.data.accounts[0].resultSizeEstimate, 1180);
assert.equal(r.data.accounts[0].nextPageToken, "50");
r = await call("search_mail", { query: "x", maxPerAccount: 50, pageTokens: { a: "50" } });
assert.equal(r.data.messages[0].id.startsWith("m50") || r.data.messages.some((m: any) => m.id === "m50"), true);
assert.ok(/^https:\/\/mail\.google\.com\/mail\/\?authuser=a%40x\.com#all\/thread-f:\d+$/.test(r.data.messages[0].link ?? "") || r.data.messages[0].link === undefined);
console.log("search_mail paging ok");

// exact count walks all pages
r = await call("count_mail", { query: "x" });
assert.equal(r.data.accounts[0].count, 1200);
r = await call("count_mail", { query: "x", maxCount: 700 });
assert.equal(r.data.accounts[0].count, 700);
assert.equal(r.data.accounts[0].capped, true);
r = await call("count_mail", { query: "x", exact: false });
assert.equal(r.data.accounts[0].estimate, 1180);
console.log("count_mail ok");

// top senders
r = await call("top_senders", { query: "x", sample: 300, top: 2, by: "domain" });
const top = r.data.accounts[0].top;
assert.equal(r.data.accounts[0].sampled, 300);
assert.deepEqual(top.map((t: any) => t.sender), ["snapfish.com", "bank.com"]);
assert.equal(top[0].count, 200);
console.log("top_senders ok");

// bulk: dry run does nothing, real run chunks and trashes
r = await call("modify_by_query", { account: "a", query: "from:snapfish", trash: true });
assert.equal(r.data.dryRun, true);
assert.equal(batch.length, 0);
assert.equal(r.data.wouldAffect, 1000);
r = await call("modify_by_query", { account: "a", query: "from:snapfish", trash: true, dryRun: false, maxMessages: 1200 });
assert.equal(r.data.affected, 1200);
assert.equal(batch.length, 2);
assert.equal(batch[0].ids.length, 1000);
assert.deepEqual(batch[0].addLabelIds, ["TRASH"]);
assert.deepEqual(batch[0].removeLabelIds, ["INBOX"]);
r = await call("modify_by_query", { account: "a", query: "from:snapfish", dryRun: false });
assert.equal(r.isError, true); // nothing to do
console.log("modify_by_query ok");

const names = (await client.listTools()).tools.map((t) => t.name);
for (const n of ["count_mail","top_senders","get_message","create_label","list_drafts","update_draft","untrash_messages","trash_threads","modify_threads","forward_message","modify_by_query"]) {
  assert.ok(names.includes(n), n);
}
console.log("tool count:", names.length, "\nALL OK");
process.exit(0);
