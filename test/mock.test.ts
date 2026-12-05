import assert from "node:assert/strict";
import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { InMemoryTransport } from "@modelcontextprotocol/sdk/inMemory.js";
import { registerTools } from "../src/tools.js";
import { buildRaw } from "../src/mail.js";
import type { Account, Clients } from "../src/accounts.js";

const accounts: Account[] = [
  { alias: "main", email: "main@x.com", refreshToken: "r1" },
  { alias: "bad", email: "bad@x.com", refreshToken: "r2" },
];
const sent: any[] = [];
const fake = (a: Account): Clients => {
  if (a.alias === "bad") {
    const boom = async () => { throw new Error("invalid_grant"); };
    return { account: a, gmail: { users: { messages: { list: boom } } } as any, calendar: { calendarList: { list: boom } } as any };
  }
  const hdr = (n: string, v: string) => ({ name: n, value: v });
  return {
    account: a,
    gmail: {
      users: {
        messages: {
          list: async () => ({ data: { messages: [{ id: "m1" }] } }),
          get: async () => ({ data: { id: "m1", threadId: "t1", internalDate: "1000", labelIds: ["UNREAD"], snippet: "hi",
            payload: { headers: [hdr("From", "a@b.com"), hdr("Subject", "Hello"), hdr("Date", "Mon")] } } }),
          send: async (x: any) => { sent.push(x); return { data: { id: "s1", threadId: "t1" } }; },
          batchModify: async () => ({}),
        },
      },
    } as any,
    calendar: {
      calendarList: { list: async () => ({ data: { items: [{ id: "primary", summary: "Me" }] } }) },
      events: { list: async () => ({ data: { items: [{ id: "e1", summary: "Standup", start: { dateTime: "2026-12-08T09:00:00-05:00" }, end: { dateTime: "2026-12-08T09:30:00-05:00" } }] } }) },
    } as any,
  };
};

const server = new McpServer({ name: "t", version: "0" });
registerTools(server, accounts, fake);
const [ct, st] = InMemoryTransport.createLinkedPair();
const client = new Client({ name: "c", version: "0" });
await Promise.all([server.connect(st), client.connect(ct)]);

const call = async (name: string, args: any = {}) => {
  const r: any = await client.callTool({ name, arguments: args });
  return { isError: r.isError, data: JSON.parse(r.content[0].text.replace(/^Error: /, '"$&"').startsWith('""') ? "null" : r.content[0].text.startsWith("Error") ? "null" : r.content[0].text), raw: r.content[0].text };
};

const tools = (await client.listTools()).tools.map((t) => t.name);
assert.ok(["search_mail", "digest", "agenda", "send_mail", "read_thread"].every((n) => tools.includes(n)));

let r = await call("search_mail", { query: "is:unread" });
assert.equal(r.data.messages.length, 1);
assert.equal(r.data.errors[0].account, "bad"); // one broken account doesn't hide the other
console.log("search_mail ok (partial failure isolated)");

r = await call("agenda", { days: 7 });
assert.equal(r.data.events.length, 1);
assert.equal(r.data.errors.length, 1);
console.log("agenda ok");

r = await call("send_mail", { account: "main", to: "x@y.com", subject: "Hi", body: "Body" });
assert.equal(r.data.sent, true);
assert.equal(sent[0].requestBody.raw.includes("="), false);
console.log("send_mail ok");

r = await call("modify_messages", { account: "main", messageIds: ["m1"], removeLabelIds: ["UNREAD"] });
assert.equal(r.data.modified, 1);

r = await call("send_mail", { account: "nope", to: "x@y.com", subject: "s", body: "b" });
assert.equal(r.isError, true);

assert.throws(() => buildRaw({ from: "a@b.com", to: "x@y.com\r\nBcc: evil@z.com", subject: "s", body: "b" }));
console.log("header injection blocked");
console.log("ALL OK");
process.exit(0);
