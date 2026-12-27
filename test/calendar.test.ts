import assert from "node:assert/strict";
import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { InMemoryTransport } from "@modelcontextprotocol/sdk/inMemory.js";
import { registerTools } from "../src/tools.js";
import { normRecurrence } from "../src/common.js";
import type { Account, Clients } from "../src/accounts.js";

const accounts: Account[] = [{ alias: "ron", email: "ron@x.com", refreshToken: "r" }];
const inserts: any[] = [];
const patches: any[] = [];
const gets: any[] = [];
const stored = {
  id: "ev1",
  summary: "Repo work",
  description: "Old notes",
  location: "Home",
  start: { dateTime: "2026-12-30T06:00:00-05:00", timeZone: "America/New_York" },
  end: { dateTime: "2026-12-30T08:00:00-05:00", timeZone: "America/New_York" },
  recurrence: ["RRULE:FREQ=WEEKLY;BYDAY=WE"],
  status: "confirmed",
  organizer: { email: "ron@x.com" },
  attendees: [{ email: "g@y.com", responseStatus: "needsAction" }],
  htmlLink: "https://calendar.google.com/event?eid=1",
};
const fake = (a: Account): Clients => ({
  account: a,
  gmail: {} as any,
  calendar: {
    events: {
      insert: async (x: any) => { inserts.push(x); return { data: { id: "new1", htmlLink: "L", recurrence: x.requestBody.recurrence } }; },
      get: async (x: any) => { gets.push(x); return { data: stored }; },
      patch: async (x: any) => { patches.push(x); return { data: { ...stored, ...x.requestBody } }; },
    },
  } as any,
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

// create_event: old call shape is unchanged (primary calendar, no recurrence, no invites)
let r = await call("create_event", { account: "ron", title: "T", start: "2027-01-04T07:00:00-05:00", end: "2027-01-04T08:15:00-05:00" });
assert.equal(r.data.eventId, "new1");
assert.equal(inserts[0].calendarId, "primary");
assert.equal(inserts[0].sendUpdates, "none");
assert.equal(inserts[0].requestBody.recurrence, undefined);
assert.deepEqual(inserts[0].requestBody.start, { dateTime: "2027-01-04T07:00:00-05:00", timeZone: "America/New_York" });

// create_event: repeating, on another calendar, all-day
r = await call("create_event", {
  account: "ron", calendarId: "family@group.calendar.google.com", title: "Breakfast",
  start: "2027-01-04", end: "2027-01-05", recurrence: ["FREQ=WEEKLY;BYDAY=MO,TU,WE,TH", "EXDATE;VALUE=DATE:20270118"],
});
assert.equal(inserts[1].calendarId, "family@group.calendar.google.com");
assert.deepEqual(inserts[1].requestBody.start, { date: "2027-01-04" });
assert.deepEqual(inserts[1].requestBody.recurrence, ["RRULE:FREQ=WEEKLY;BYDAY=MO,TU,WE,TH", "EXDATE;VALUE=DATE:20270118"]);
console.log("create_event ok (default unchanged, recurrence + calendarId)");

assert.deepEqual(normRecurrence(["rrule:FREQ=DAILY", " FREQ=DAILY;COUNT=3 "]), ["rrule:FREQ=DAILY", "RRULE:FREQ=DAILY;COUNT=3"]);

// get_event returns the description and the rest
r = await call("get_event", { account: "ron", eventId: "ev1" });
assert.equal(gets[0].calendarId, "primary");
assert.equal(r.data.description, "Old notes");
assert.deepEqual(r.data.recurrence, ["RRULE:FREQ=WEEKLY;BYDAY=WE"]);
assert.equal(r.data.attendees[0].email, "g@y.com");
assert.equal(r.data.timeZone, "America/New_York");
console.log("get_event ok");

// update_event patches only what is passed, no guest notifications by default
r = await call("update_event", { account: "ron", eventId: "ev1", description: "Old notes\n- review the LCSP doc" });
assert.equal(patches[0].sendUpdates, "none");
assert.deepEqual(Object.keys(patches[0].requestBody), ["description"]);
assert.equal(r.data.updated, true);
assert.equal(r.data.eventId, "ev1");
r = await call("update_event", { account: "ron", eventId: "ev1", calendarId: "c2", start: "2026-12-30T06:30:00-05:00", end: "2026-12-30T08:00:00-05:00", location: "" });
assert.equal(patches[1].calendarId, "c2");
assert.deepEqual(patches[1].requestBody, {
  location: "",
  start: { dateTime: "2026-12-30T06:30:00-05:00", timeZone: "America/New_York" },
  end: { dateTime: "2026-12-30T08:00:00-05:00", timeZone: "America/New_York" },
});
r = await call("update_event", { account: "ron", eventId: "ev1" });
assert.equal(r.isError, true); // nothing to change
assert.equal(patches.length, 2);
r = await call("update_event", { account: "ron", eventId: "ev1", title: "X", sendUpdates: "all" });
assert.equal(patches[2].sendUpdates, "all");
console.log("update_event ok");

const names = (await client.listTools()).tools.map((t) => t.name);
for (const n of ["create_event", "get_event", "update_event", "delete_event"]) assert.ok(names.includes(n), n);
console.log("tool count:", names.length, "\nALL OK");
process.exit(0);
