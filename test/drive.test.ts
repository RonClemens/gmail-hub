import assert from "node:assert/strict";
import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { InMemoryTransport } from "@modelcontextprotocol/sdk/inMemory.js";
import { DriveStore, q } from "../src/driveStore.js";
import { registerStoreTools } from "../src/storeTools.js";
import type { Account, Clients } from "../src/accounts.js";

assert.equal(q("O'Brien \\ x"), "'O\\'Brien \\\\ x'");

// ---------- a tiny in-memory Google Drive ----------
const FOLDER = "application/vnd.google-apps.folder";
type DFile = { id: string; name: string; mimeType: string; parents: string[]; size?: string; modifiedTime: string; properties?: Record<string, string>; trashed?: boolean; bytes?: Buffer; createdTime: string };
const files = new Map<string, DFile>();
let n = 0;
const mk = (name: string, mimeType: string, parent: string, extra: Partial<DFile> = {}) => {
  const id = `f${++n}`;
  files.set(id, { id, name, mimeType, parents: [parent], modifiedTime: "2026-12-20T12:00:00Z", createdTime: new Date(Date.UTC(2026, 0, 1, 0, n)).toISOString(), ...extra });
  return id;
};
// Something outside the filing tree with the same name, to prove search stays inside.
mk("bill.pdf", "application/pdf", "root", { bytes: Buffer.from("x"), size: "1" });
const unq = (s: string) => s.replace(/\\'/g, "'").replace(/\\\\/g, "\\");

function matches(f: DFile, query: string): boolean {
  if (/trashed = false/.test(query) && f.trashed) return false;
  let m;
  const parent = query.match(/'((?:[^'\\]|\\.)*)' in parents/);
  if (parent && !f.parents.includes(unq(parent[1]))) return false;
  if ((m = query.match(/name = '((?:[^'\\]|\\.)*)'/)) && f.name !== unq(m[1])) return false;
  if ((m = query.match(/name contains '((?:[^'\\]|\\.)*)'/)) && !f.name.toLowerCase().includes(unq(m[1]).toLowerCase())) return false;
  if ((m = query.match(/mimeType = '([^']*)'/)) && f.mimeType !== m[1]) return false;
  if ((m = query.match(/mimeType != '([^']*)'/)) && f.mimeType === m[1]) return false;
  if ((m = query.match(/mimeType contains '([^']*)'/)) && !f.mimeType.includes(m[1])) return false;
  if ((m = query.match(/modifiedTime > '([^']*)'/)) && !(f.modifiedTime > m[1])) return false;
  if (/properties has \{ key='tagged' and value='1' \}/.test(query) && f.properties?.tagged !== "1") return false;
  return true;
}
const view = (f: DFile) => {
  const { bytes, trashed, ...rest } = f;
  return { ...rest, webViewLink: `https://drive.google.com/file/d/${f.id}/view`, ...(f.mimeType.startsWith("image/") || f.mimeType === "application/pdf" ? { thumbnailLink: `https://lh3.test/${f.id}=s220` } : {}) };
};
const writes: string[] = [];
const fakeDrive: any = {
  files: {
    list: async ({ q: query, orderBy }: any) => {
      let out = [...files.values()].filter((f) => matches(f, query));
      if (orderBy === "createdTime") out.sort((a, b) => a.createdTime.localeCompare(b.createdTime));
      if (orderBy === "modifiedTime desc") out.sort((a, b) => b.modifiedTime.localeCompare(a.modifiedTime));
      return { data: { files: out.map(view) } };
    },
    get: async ({ fileId, alt }: any) => {
      if (fileId === "root") return { data: { id: "root-real-id", name: "My Drive" } };
      const f = files.get(fileId);
      if (!f) throw Object.assign(new Error("File not found"), { code: 404 });
      if (alt === "media") return { data: f.bytes!.buffer.slice(f.bytes!.byteOffset, f.bytes!.byteOffset + f.bytes!.length) };
      return { data: view(f) };
    },
    create: async ({ requestBody, media }: any) => {
      writes.push(`create ${requestBody.name}`);
      let bytes: Buffer | undefined;
      if (media) {
        const chunks: Buffer[] = [];
        for await (const c of media.body) chunks.push(Buffer.from(c));
        bytes = Buffer.concat(chunks);
      }
      const id = mk(requestBody.name, requestBody.mimeType ?? media?.mimeType, requestBody.parents[0], bytes ? { bytes, size: String(bytes.length), modifiedTime: "2026-12-27T15:00:00Z" } : {});
      return { data: { id } };
    },
    update: async ({ fileId, requestBody, addParents, removeParents }: any) => {
      writes.push(`update ${fileId}`);
      const f = files.get(fileId)!;
      if (requestBody?.name) f.name = requestBody.name;
      if (requestBody?.properties) {
        f.properties = { ...(f.properties ?? {}) };
        for (const [k, v] of Object.entries(requestBody.properties)) v === null ? delete f.properties[k] : (f.properties[k] = v as string);
      }
      if (addParents) f.parents = [...f.parents.filter((p) => !String(removeParents).split(",").includes(p)), addParents];
      return { data: { id: fileId } };
    },
    export: async () => ({ data: new TextEncoder().encode("%PDF-EXPORT").buffer }),
  },
};
assert.equal(fakeDrive.files.delete, undefined); // the store must never need delete

const store = new DriveStore({
  drive: fakeDrive,
  rootName: "Filing",
  label: "Google Drive (main)",
  token: async () => "tok",
  fetchBytes: async (url, headers) => {
    assert.equal(headers.Authorization, "Bearer tok");
    assert.match(url, /=s1600$/);
    return { ok: true, contentType: "image/jpeg", bytes: Buffer.from("THUMB") };
  },
});

// ---------- gmail fake for save_attachment ----------
const accounts: Account[] = [{ alias: "main", email: "main@x.com", refreshToken: "r" }];
const fakeClients = (a: Account): Clients => ({
  account: a,
  calendar: {} as any,
  gmail: {
    users: {
      messages: {
        get: async () => ({ data: { payload: { parts: [{ filename: "Verizon bill.pdf", mimeType: "application/pdf", body: { attachmentId: "a1" } }] } } }),
        attachments: { get: async () => ({ data: { data: Buffer.from("%PDF-VZ").toString("base64url") } }) },
      },
    },
  } as any,
});

const server = new McpServer({ name: "t", version: "0" });
registerStoreTools(server, store, "drive", accounts, fakeClients);
const [ct, st] = InMemoryTransport.createLinkedPair();
const client = new Client({ name: "c", version: "0" });
await Promise.all([server.connect(st), client.connect(ct)]);
const call = async (name: string, args: any = {}) => (await client.callTool({ name, arguments: args })) as any;
const json = (r: any) => JSON.parse(r.content[0].text);

const names = (await client.listTools()).tools.map((t) => t.name).sort();
assert.deepEqual(names, ["drive_list", "drive_list_tags", "drive_mkdir", "drive_move", "drive_read", "drive_rename", "drive_save_attachment", "drive_search", "drive_tag"]);

// First use creates the top folder; mkdir builds the tree and is idempotent.
let r = json(await call("drive_mkdir", { path: "/Inbox" }));
assert.deepEqual(r.created, ["/Inbox"]);
const filing = [...files.values()].find((f) => f.name === "Filing")!;
assert.deepEqual(filing.parents, ["root"]);
r = json(await call("drive_mkdir", { path: "/Bills/2026" }));
assert.deepEqual(r.created, ["/Bills", "/Bills/2026"]);
assert.deepEqual(json(await call("drive_mkdir", { path: "/Bills/2026" })).created, []);
assert.equal((await call("drive_mkdir", { path: "/Bills/2026", parents: false })).isError, true);

// Phone uploads land in Inbox
const inbox = [...files.values()].find((f) => f.name === "Inbox")!;
mk("PXL_20261226.jpg", "image/jpeg", inbox.id, { bytes: Buffer.from("JPG"), size: "3", modifiedTime: "2026-12-26T10:00:00Z" });
mk("huge scan.jpg", "image/jpeg", inbox.id, { bytes: Buffer.alloc(10), size: "5000000" });
mk("O'Brien receipt.pdf", "application/pdf", inbox.id, { bytes: Buffer.from("%PDF-R"), size: "6" });
mk("Notes doc", "application/vnd.google-apps.document", inbox.id, {});

r = json(await call("drive_list", { path: "/Inbox" }));
assert.equal(r.count, 4);
assert.equal(r.folder.path, "/Inbox");
assert.equal(r.entries[0].name, "PXL_20261226.jpg");
assert.match(r.entries[0].link, /^https:\/\/drive\.google\.com\/file\/d\//);
r = json(await call("drive_list", { path: "/" }));
assert.deepEqual(r.entries.map((e: any) => e.path).sort(), ["/Bills", "/Inbox"]);
assert.equal((await call("drive_list", { path: "/Nope" })).isError, true);

// read
let raw = await call("drive_read", { path: "/Inbox/PXL_20261226.jpg" });
assert.equal(Buffer.from(raw.content[1].data, "base64").toString(), "JPG");
raw = await call("drive_read", { path: "/Inbox/huge scan.jpg" });
assert.equal(Buffer.from(raw.content[2].data, "base64").toString(), "THUMB");
raw = await call("drive_read", { path: "/Inbox/O'Brien receipt.pdf" });
assert.ok(raw.content.some((c: any) => c.type === "image")); // Drive makes PDF thumbnails
assert.ok(raw.content.some((c: any) => c.type === "resource" && Buffer.from(c.resource.blob, "base64").toString() === "%PDF-R"));

// search stays inside the filing tree
r = json(await call("drive_search", { name: "bill" }));
assert.equal(r.count, 0);
r = json(await call("drive_search", { contentType: "image/", under: "/Inbox" }));
assert.equal(r.count, 2);
r = json(await call("drive_search", { name: "o'brien" }));
assert.equal(r.results[0].path, "/Inbox/O'Brien receipt.pdf");
r = json(await call("drive_search", { modifiedAfter: "2026-12-25" }));
assert.deepEqual(r.results.map((e: any) => e.name), ["PXL_20261226.jpg"]);

// move with rename into a new folder; never replaces
r = json(await call("drive_move", { from: "/Inbox/O'Brien receipt.pdf", to: "/Receipts/2026/2026-12-20 OBrien receipt.pdf" }));
assert.equal(r.to, "/Receipts/2026/2026-12-20 OBrien receipt.pdf");
const moved = [...files.values()].find((f) => f.name === "2026-12-20 OBrien receipt.pdf")!;
assert.equal(moved.parents.length, 1);
assert.equal(files.get(moved.parents[0])!.name, "2026");
mk("dup.jpg", "image/jpeg", inbox.id, { bytes: Buffer.from("a"), size: "1" });
mk("dup.jpg", "image/jpeg", files.get(moved.parents[0])!.id, { bytes: Buffer.from("b"), size: "1" });
raw = await call("drive_move", { from: "/Inbox/dup.jpg", to: "/Receipts/2026/dup.jpg" });
assert.equal(raw.isError, true);
assert.match(raw.content[0].text, /Already exists/);
raw = await call("drive_move", { from: "/Inbox/dup.jpg", to: "/Receipts/2026/dup.jpg", overwrite: true });
assert.match(raw.content[0].text, /never replace/);

// rename in place
r = json(await call("drive_rename", { path: "/Inbox/PXL_20261226.jpg", newName: "2026-12-26 Newport Water bill.jpg" }));
assert.equal(r.to, "/Inbox/2026-12-26 Newport Water bill.jpg");

// tags in file properties
r = json(await call("drive_tag", { path: "/Inbox/2026-12-26 Newport Water bill.jpg", add: ["Waites Wharf", "Needs Ron"] }));
assert.deepEqual(r.tags, ["Waites Wharf", "Needs Ron"]);
assert.deepEqual(r.createdTags, ["Waites Wharf", "Needs Ron"]);
r = json(await call("drive_tag", { path: "/Inbox/2026-12-26 Newport Water bill.jpg", add: ["waites wharf"], remove: ["needs ron"] }));
assert.deepEqual(r.tags, ["Waites Wharf"]);
assert.deepEqual(r.createdTags, []);
assert.deepEqual(json(await call("drive_list_tags")), ["Waites Wharf"]);
r = json(await call("drive_tag", { path: "/Inbox/2026-12-26 Newport Water bill.jpg", remove: ["Waites Wharf"] }));
assert.deepEqual(r.tags, []);
assert.deepEqual(json(await call("drive_list_tags")), []);

// Gmail attachment into Drive, with suffix on a clash
r = json(await call("drive_save_attachment", { account: "main", messageId: "m1", filename: "Verizon bill.pdf" }));
assert.equal(r.saved.path, "/Inbox/Verizon bill.pdf");
r = json(await call("drive_save_attachment", { account: "main", messageId: "m1", filename: "Verizon bill.pdf" }));
assert.equal(r.saved.path, "/Inbox/Verizon bill (2).pdf");
assert.equal((await call("drive_save_attachment", { account: "main", messageId: "m1", filename: "Verizon bill.pdf", overwrite: true })).isError, true);

// Google-native files are exported as PDF when read
const { bytes, contentType } = await store.download("/Inbox/Notes doc");
assert.equal(contentType, "application/pdf");
assert.equal(bytes.toString(), "%PDF-EXPORT");

// Exactly one top folder was ever created
assert.equal([...files.values()].filter((f) => f.name === "Filing").length, 1);
console.log("drive ok\nALL OK");
process.exit(0);
