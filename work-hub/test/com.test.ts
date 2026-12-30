import assert from "node:assert/strict";
import { COM_SCRIPTS, ComOutlook } from "../src/outlook/com.js";

const seen: { script: string; env: Record<string, string> }[] = [];
const run = async (script: string, env: Record<string, string>) => {
  seen.push({ script, env });
  if (script === COM_SCRIPTS.unread) return JSON.stringify([{ id: "EID1", fromName: "Sam", fromAddress: "sam@example.local", subject: "Hi", received: "2026-12-30T08:15:00", unread: true, preview: "p" }]);
  if (script === COM_SCRIPTS.agenda) return JSON.stringify([{ id: "A1", title: "Leave", start: "2026-12-31T00:00:00", end: "2027-01-01T00:00:00", allDay: true, busy: 3 }]);
  if (script === COM_SCRIPTS.event) return JSON.stringify([{ id: "NEW" }]);
  if (script === COM_SCRIPTS.search) return JSON.stringify({ id: "single" }); // PowerShell can return one object
  return "[]";
};
const com = new ComOutlook({ tz: "America/New_York", run });

assert.deepEqual(await com.unread(24, 10), [{ id: "EID1", conversationId: undefined, from: "Sam <sam@example.local>", subject: "Hi", received: "2026-12-30T08:15:00-05:00", preview: "p", unread: true }]);
assert.deepEqual(seen[0].env, { WH_HOURS: "24", WH_MAX: "10" });

const evil = `x'; Remove-Item C:\\ -Recurse; '`;
const found = await com.search(evil, 5);
assert.equal(found.length, 1);
assert.equal(seen[1].env.WH_QUERY, evil, "the query reaches PowerShell only as an environment value");
assert.ok(!seen[1].script.includes("Remove-Item"), "the script text never contains caller input");

const ag = await com.agenda(new Date(), new Date(Date.now() + 86400000));
assert.deepEqual([ag.events[0].start, ag.events[0].allDay, ag.events[0].showAs], ["2026-12-31", true, "oof"]);

await com.createEvent({ title: "Block", start: "2027-01-04", end: "2027-01-04" });
const e = seen.at(-1)!.env;
assert.deepEqual([e.WH_START, e.WH_END, e.WH_ALLDAY], ["2027-01-04T00:00:00", "2027-01-05T00:00:00", "1"]);
assert.ok(!COM_SCRIPTS.event.includes("Recipients"), "calendar blocks never invite anyone");
await assert.rejects(() => com.createEvent({ title: "x", start: "2027-01-04", end: "2027-01-04", calendarId: "other" }), /default calendar only/);
console.log("com ok");
