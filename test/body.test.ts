import assert from "node:assert/strict";
import { bodyText } from "../src/mail.js";
const long = "word ".repeat(10000); // 50,000 chars
const part: any = { mimeType: "text/plain", body: { data: Buffer.from(long).toString("base64url") } };
assert.equal(bodyText(part, 60000).length, long.length); // full email, no marker
const first = bodyText(part, 30000);
assert.ok(first.includes("showing characters 0-30000 of 50000") && first.includes("offset=30000"));
const rest = bodyText(part, 30000, 30000);
assert.ok(rest.startsWith("[continuing from character 30000 of 50000]"));
assert.ok(!rest.includes("[truncated")); // reached the end
console.log("body limits and continuation ok");
import { mailLink } from "../src/mail.js";
assert.equal(
  mailLink("clem999@gmail.com", "1a22a615236b6dc5"),
  "https://mail.google.com/mail/?authuser=clem999%40gmail.com#all/thread-f:1883250203913055685",
);
console.log("link format ok");
