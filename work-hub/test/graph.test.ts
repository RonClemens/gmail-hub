import assert from "node:assert/strict";
import { GraphOutlook } from "../src/outlook/graph.js";
import { graphScopes } from "../src/outlook/graphAuth.js";
import { fakeFetch } from "./fake.js";

const base = "https://graph.microsoft.us";
const { f, calls } = fakeFetch((c) => {
  const u = new URL(c.url);
  if (u.pathname.endsWith("/mailFolders/inbox/messages")) {
    return {
      json: {
        value: [{ id: "m1", conversationId: "c1", subject: "Review", from: { emailAddress: { name: "Alex", address: "alex@example.local" } }, receivedDateTime: "2026-12-30T13:00:00Z", bodyPreview: "hi", isRead: false, webLink: "https://outlook/m1" }],
        "@odata.nextLink": `${base}/v1.0/next-page`,
      },
    };
  }
  if (u.pathname.endsWith("/next-page")) return { json: { value: [{ id: "m2", subject: "Two", receivedDateTime: "2026-12-30T12:00:00Z", isRead: false }] } };
  if (u.pathname.endsWith("/me/calendars")) return { json: { value: [{ id: "cal1", name: "Calendar" }, { id: "cal2", name: "Team" }, { id: "bad", name: "Broken" }] } };
  if (u.pathname.includes("/calendars/bad/")) return { status: 403, json: { error: { message: "Access denied" } } };
  if (u.pathname.endsWith("/calendarView")) {
    const shared = { id: "e1", iCalUId: "uid1", subject: "Standup", start: { dateTime: "2026-12-30T09:00:00.0000000" }, end: { dateTime: "2026-12-30T09:15:00.0000000" }, isAllDay: false };
    return {
      json: {
        value: u.pathname.includes("cal1")
          ? [shared, { id: "e2", subject: "Leave", start: { dateTime: "2026-12-31T00:00:00.0000000" }, end: { dateTime: "2027-01-01T00:00:00.0000000" }, isAllDay: true }, { id: "e3", subject: "Gone", isCancelled: true, start: {}, end: {} }]
          : [{ ...shared, id: "e1-copy" }],
      },
    };
  }
  if (u.pathname.endsWith("/me/events") && c.method === "POST") return { status: 201, json: { id: "new", webLink: "https://outlook/new" } };
  if (u.pathname.endsWith("/createReply")) return { status: 201, json: { id: "d1", webLink: "w" } };
  if (u.pathname.endsWith("/messages/d1") && c.method === "PATCH") return { json: { id: "d1" } };
  if (u.pathname.endsWith("/messages/oops")) return { status: 404, json: { error: { code: "ErrorItemNotFound", message: "The specified object was not found in the store." } } };
  return { status: 500, json: { error: { message: `unexpected ${c.method} ${u.pathname}` } } };
});

const g = new GraphOutlook({ graphBase: base, token: async () => "tok", tz: "America/New_York", fetch: f });

const unread = await g.unread(24, 10);
assert.equal(unread.length, 2, "follows nextLink");
assert.deepEqual(unread[0], { id: "m1", conversationId: "c1", from: "Alex <alex@example.local>", subject: "Review", received: "2026-12-30T08:00:00-05:00", preview: "hi", unread: true, link: "https://outlook/m1" });
const first = new URL(calls[0].url);
assert.match(first.searchParams.get("$filter")!, /^receivedDateTime ge \S+Z and isRead eq false$/);
assert.equal(first.searchParams.get("$orderby"), "receivedDateTime desc");
assert.equal(calls[0].headers.Authorization, "Bearer tok");
assert.match(calls[0].headers.Prefer, /outlook\.timezone="America\/New_York"/);

const ag = await g.agenda(new Date("2026-12-30T05:00:00Z"), new Date("2027-01-02T05:00:00Z"));
assert.deepEqual(ag.events.map((e) => [e.title, e.start, e.allDay]), [
  ["Standup", "2026-12-30T09:00:00-05:00", false],
  ["Leave", "2026-12-31", true],
], "dedupes one meeting seen on two calendars, drops cancelled, keeps all-day as a date");
assert.equal(ag.errors.length, 1);
assert.match(ag.errors[0], /Broken: Graph 403: Access denied/);

calls.length = 0;
await g.createEvent({ title: "Focus", start: "2026-12-31T06:00:00-05:00", end: "2026-12-31T07:00:00-05:00" });
const ev = JSON.parse(calls[0].body!);
assert.deepEqual(ev.start, { dateTime: "2026-12-31T11:00:00", timeZone: "UTC" });
assert.equal(ev.attendees, undefined, "never invites anyone");
calls.length = 0;
await g.createEvent({ title: "Off", start: "2027-01-04", end: "2027-01-04" });
const ad = JSON.parse(calls[0].body!);
assert.deepEqual([ad.isAllDay, ad.start.dateTime, ad.end.dateTime], [true, "2027-01-04T00:00:00", "2027-01-05T00:00:00"]);

calls.length = 0;
await g.createDraft({ to: ["boss@example.local"], subject: "", body: "Sounds good", replyToId: "m1" });
assert.deepEqual(JSON.parse(calls[0].body!), { comment: "Sounds good" });
assert.equal(calls[1].method, "PATCH");

await assert.rejects(() => g.getMessage("oops"), /Graph 404: The specified object was not found/);
await assert.rejects(() => g.createDraft({ to: ["a@b\r\nBcc: x@y"], subject: "s", body: "b" }), /line breaks/);

// Read-only scopes unless writes/send are on, and qualified for the right cloud.
assert.deepEqual(graphScopes("gcchigh", false, false), ["offline_access", `${base}/User.Read`, `${base}/Mail.Read`, `${base}/Calendars.Read`]);
assert.ok(graphScopes("dod", true, true).includes("https://dod-graph.microsoft.us/Mail.Send"));
console.log("graph ok");
