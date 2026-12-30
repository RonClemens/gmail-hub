import assert from "node:assert/strict";
import { nextDay, zonedFromInstant, zonedFromLocal } from "../src/util.js";

const tz = "America/New_York";
assert.equal(zonedFromInstant("2026-12-30T11:00:00Z", tz), "2026-12-30T06:00:00-05:00");
assert.equal(zonedFromInstant("2026-07-01T11:00:00Z", tz), "2026-07-01T07:00:00-04:00");
assert.equal(zonedFromLocal("2026-12-30T06:00:00.0000000", tz), "2026-12-30T06:00:00-05:00");
assert.equal(zonedFromLocal("2026-07-01T06:00:00", tz), "2026-07-01T06:00:00-04:00");
// Day after the spring change (Mar 14 2027) and the day before.
assert.equal(zonedFromLocal("2027-03-13T09:00:00", tz), "2027-03-13T09:00:00-05:00");
assert.equal(zonedFromLocal("2027-03-15T09:00:00", tz), "2027-03-15T09:00:00-04:00");
assert.equal(zonedFromLocal("2026-12-30T00:30:00", "UTC"), "2026-12-30T00:30:00+00:00");
assert.equal(nextDay("2026-12-31"), "2027-01-01");
console.log("time ok");
