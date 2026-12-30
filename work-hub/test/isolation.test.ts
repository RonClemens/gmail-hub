import assert from "node:assert/strict";
import { readFileSync, readdirSync } from "node:fs";
import { join } from "node:path";

// The Render service builds and runs only the root package. Keep it that way.
const root = join(import.meta.dirname, "..", "..");
const rootTs = JSON.parse(readFileSync(join(root, "tsconfig.json"), "utf8"));
assert.deepEqual(rootTs.include, ["src"], "root build must not include work-hub");
for (const f of readdirSync(join(root, "src"))) {
  assert.doesNotMatch(readFileSync(join(root, "src", f), "utf8"), /work-hub/, `root src/${f} must not import work-hub`);
}
assert.doesNotMatch(readFileSync(join(root, "render.yaml"), "utf8"), /work-hub/);
const rootPkg = JSON.parse(readFileSync(join(root, "package.json"), "utf8"));
assert.ok(!rootPkg.workspaces, "work-hub is not an npm workspace of the Render package");

// No work-network specifics in this public repo: only example.local placeholders.
const here = join(import.meta.dirname, "..");
const files = ["README.md", ".env.example", ...readdirSync(join(here, "src"), { recursive: true }).map((f) => join("src", String(f)))].filter((f) => /\.(ts|md|example)$/.test(f));
for (const f of files) {
  const text = readFileSync(join(here, f), "utf8");
  for (const host of text.match(/https?:\/\/[a-z0-9.-]+/gi) ?? []) {
    assert.match(host, /example\.local|microsoftonline\.(com|us)|graph\.microsoft\.(com|us)|dod-graph\.microsoft\.us|127\.0\.0\.1|localhost|modelcontextprotocol|schemas\.(xmlsoap|microsoft)\.|learn\.microsoft\.com|nodejs\.org|docs\.continue\.dev|microsoft\.com\/devicelogin/, `${f}: unexpected host ${host}`);
  }
}
console.log("isolation ok");
