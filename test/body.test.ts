import assert from "node:assert/strict";
import { bodyText } from "../src/mail.js";
const long = "word ".repeat(10000); // 50,000 chars
const part: any = { mimeType: "text/plain", body: { data: Buffer.from(long).toString("base64url") } };
assert.equal(bodyText(part, 60000).length, long.length); // full email, no marker
const cut = bodyText(part, 30000);
assert.ok(cut.includes("[truncated: showing 30000 of 50000"));
console.log("body limits ok");
