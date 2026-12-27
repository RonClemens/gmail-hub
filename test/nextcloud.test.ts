import assert from "node:assert/strict";
import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { InMemoryTransport } from "@modelcontextprotocol/sdk/inMemory.js";
import { Nextcloud, cleanPath, loadNextcloudConfig, type FetchLike } from "../src/nextcloud.js";
import { registerNextcloudTools, safeName, withSuffix } from "../src/ncTools.js";
import type { Account, Clients } from "../src/accounts.js";

// ---------- pure helpers ----------
assert.equal(cleanPath("Inbox//a/./b/"), "/Inbox/a/b");
assert.equal(cleanPath("/"), "/");
assert.throws(() => cleanPath("/Inbox/../etc"));
assert.throws(() => cleanPath("a\\b"));
assert.equal(safeName(' bill: "Dec"/2026 '), "bill- -Dec--2026");
assert.equal(withSuffix("a.pdf", 2), "a (2).pdf");
assert.equal(withSuffix("README", 3), "README (3)");
assert.equal(loadNextcloudConfig({}), undefined);
assert.throws(() => loadNextcloudConfig({ NEXTCLOUD_URL: "https://x" }));
assert.throws(() => loadNextcloudConfig({ NEXTCLOUD_URL: "http://x", NEXTCLOUD_USER: "u", NEXTCLOUD_APP_PASSWORD: "p" }));
assert.equal(loadNextcloudConfig({ NEXTCLOUD_URL: "https://x", NEXTCLOUD_USER: "u", NEXTCLOUD_APP_PASSWORD: "p" })!.root, "/");

// ---------- a tiny in-memory Nextcloud (WebDAV) ----------
const BASE = "https://cloud.test";
const USER = "ron";
const PASS = "app-pass";
const FILES = `/remote.php/dav/files/${USER}`;
type Node = { type: "file" | "folder"; bytes?: Buffer; ct?: string; mtime: Date; fileId: number; tags: Set<number> };
const fs = new Map<string, Node>();
let nextId = 100;
const add = (p: string, n: Omit<Node, "fileId" | "tags" | "mtime"> & { mtime?: Date }) =>
  fs.set(p, { mtime: new Date("2026-12-20T12:00:00Z"), ...n, fileId: nextId++, tags: new Set() });
add("/", { type: "folder" });
add("/Inbox", { type: "folder" });
add("/Inbox/IMG_0001.jpg", { type: "file", bytes: Buffer.from("JPEGDATA"), ct: "image/jpeg", mtime: new Date("2026-12-26T10:00:00Z") });
add("/Inbox/big photo.jpg", { type: "file", bytes: Buffer.alloc(4_000_000), ct: "image/jpeg" });
add("/Inbox/statement & notes.pdf", { type: "file", bytes: Buffer.from("%PDF-1.4"), ct: "application/pdf" });
add("/Inbox/note.txt", { type: "file", bytes: Buffer.from("Water bill due Jan 15"), ct: "text/plain" });
const tags = new Map<number, string>([[1, "Waites Wharf"]]);
let nextTag = 2;
const calls: string[] = [];

const enc = (p: string) => p.split("/").map(encodeURIComponent).join("/");
const urlToPath = (u: string) => {
  const path = new URL(u).pathname;
  assert.ok(path.startsWith(FILES), `unexpected url ${u}`);
  return cleanPath(decodeURIComponent(path.slice(FILES.length)) || "/");
};
const respXml = (p: string, n: Node) => `<d:response><d:href>${FILES}${enc(p)}${n.type === "folder" && p !== "/" ? "/" : ""}</d:href>
<d:propstat><d:prop><d:getlastmodified>${n.mtime.toUTCString()}</d:getlastmodified>
${n.type === "folder" ? "<d:resourcetype><d:collection/></d:resourcetype>" : `<d:resourcetype/><d:getcontentlength>${n.bytes!.length}</d:getcontentlength><d:getcontenttype>${n.ct}</d:getcontenttype>`}
<d:getetag>"e${n.fileId}"</d:getetag><oc:fileid>${n.fileId}</oc:fileid><oc:size>${n.bytes?.length ?? 0}</oc:size>
<nc:system-tags>${[...n.tags].map((t) => `<nc:system-tag oc:id="${t}">${tags.get(t)}</nc:system-tag>`).join("")}</nc:system-tags>
</d:prop><d:status>HTTP/1.1 200 OK</d:status></d:propstat></d:response>`;
const ms = (body: string) => `<?xml version="1.0"?><d:multistatus xmlns:d="DAV:" xmlns:oc="http://owncloud.org/ns" xmlns:nc="http://nextcloud.org/ns">${body}</d:multistatus>`;
const res = (status: number, body: string | Buffer = "", headers: Record<string, string> = {}) => ({
  status,
  ok: status >= 200 && status < 300,
  headers: { get: (k: string) => headers[k.toLowerCase()] ?? null },
  text: async () => body.toString(),
  arrayBuffer: async () => {
    const b = Buffer.isBuffer(body) ? body : Buffer.from(body);
    return b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength) as ArrayBuffer;
  },
});
const children = (p: string) =>
  [...fs.keys()].filter((k) => k !== p && k.startsWith(p === "/" ? "/" : p + "/") && !k.slice(p === "/" ? 1 : p.length + 1).includes("/"));

const fakeFetch: FetchLike = async (url, init) => {
  assert.equal(init.headers.Authorization, "Basic " + Buffer.from(`${USER}:${PASS}`).toString("base64"));
  calls.push(`${init.method} ${url}`);
  const u = new URL(url);
  if (u.pathname === "/index.php/core/preview") {
    const id = Number(u.searchParams.get("fileId"));
    const hit = [...fs.values()].find((n) => n.fileId === id);
    if (!hit) return res(404);
    if (hit.ct === "application/pdf") return res(404); // like a server without the PDF provider
    return res(200, Buffer.from("PREVIEWPNG"), { "content-type": "image/png" });
  }
  if (u.pathname === "/remote.php/dav/" && init.method === "SEARCH") {
    const body = String(init.body);
    const like = body.match(/<d:displayname\/><\/d:prop><d:literal>%([^<]*)%<\/d:literal>/)?.[1]?.toLowerCase();
    const ctLike = body.match(/<d:getcontenttype\/><\/d:prop><d:literal>([^<%]*)%/)?.[1];
    assert.match(body, /<d:href>\/files\/ron\/Inbox<\/d:href>/);
    const hits = [...fs.entries()].filter(
      ([p, n]) => n.type === "file" && (!like || p.toLowerCase().split("/").pop()!.includes(like.replace(/&amp;/g, "&"))) && (!ctLike || n.ct!.startsWith(ctLike)),
    );
    return res(207, ms(hits.map(([p, n]) => respXml(p, n)).join("")));
  }
  if (u.pathname === "/remote.php/dav/systemtags/") {
    if (init.method === "PROPFIND") {
      return res(207, ms(`<d:response><d:href>/remote.php/dav/systemtags/</d:href><d:propstat><d:prop/><d:status>HTTP/1.1 200 OK</d:status></d:propstat></d:response>` +
        [...tags].map(([id, name]) => `<d:response><d:href>/remote.php/dav/systemtags/${id}</d:href><d:propstat><d:prop><oc:id>${id}</oc:id><oc:display-name>${name}</oc:display-name></d:prop><d:status>HTTP/1.1 200 OK</d:status></d:propstat></d:response>`).join("")));
    }
    if (init.method === "POST") {
      const id = nextTag++;
      tags.set(id, JSON.parse(String(init.body)).name);
      return res(201, "", { "content-location": `/remote.php/dav/systemtags/${id}` });
    }
  }
  const rel = u.pathname.match(/^\/remote\.php\/dav\/systemtags-relations\/files\/(\d+)\/(\d+)$/);
  if (rel) {
    const node = [...fs.values()].find((n) => n.fileId === Number(rel[1]))!;
    const t = Number(rel[2]);
    if (init.method === "PUT") {
      if (node.tags.has(t)) return res(409);
      node.tags.add(t);
      return res(201);
    }
    if (init.method === "DELETE") return node.tags.delete(t) ? res(204) : res(404);
  }
  const p = urlToPath(url);
  const node = fs.get(p);
  switch (init.method) {
    case "PROPFIND": {
      if (!node) return res(404, `<s:message>File with name ${p} could not be located</s:message>`);
      const list = init.headers.Depth === "1" && node.type === "folder" ? [p, ...children(p)] : [p];
      return res(207, ms(list.map((k) => respXml(k, fs.get(k)!)).join("")));
    }
    case "GET":
      return node?.type === "file" ? res(200, node.bytes!, { "content-type": node.ct! }) : res(404);
    case "PUT": {
      if (node && init.headers["If-None-Match"] === "*") return res(412);
      if (!fs.get(p.slice(0, p.lastIndexOf("/")) || "/")) return res(409);
      add(p, { type: "file", bytes: Buffer.from(init.body), ct: init.headers["Content-Type"] });
      return res(201);
    }
    case "MKCOL": {
      if (node) return res(405);
      if (!fs.get(p.slice(0, p.lastIndexOf("/")) || "/")) return res(409);
      add(p, { type: "folder" });
      return res(201);
    }
    case "MOVE": {
      if (!node) return res(404);
      const dst = urlToPath(init.headers.Destination);
      if (fs.has(dst) && init.headers.Overwrite === "F") return res(412);
      if (!fs.get(dst.slice(0, dst.lastIndexOf("/")) || "/")) return res(409);
      for (const k of [...fs.keys()]) {
        if (k === p || k.startsWith(p + "/")) {
          const n = fs.get(k)!;
          fs.delete(k);
          fs.set(dst + k.slice(p.length), n);
        }
      }
      return res(201);
    }
  }
  return res(405);
};

// ---------- fake Gmail for nc_save_attachment ----------
const accounts: Account[] = [{ alias: "main", email: "main@x.com", refreshToken: "r" }];
const fakeClients = (a: Account): Clients => ({
  account: a,
  calendar: {} as any,
  gmail: {
    users: {
      messages: {
        get: async () => ({
          data: {
            id: "m1",
            payload: {
              parts: [
                { mimeType: "text/plain", body: { data: "" } },
                { filename: "Invoice 4411.pdf", mimeType: "application/pdf", body: { attachmentId: "fresh-id", size: 7 } },
              ],
            },
          },
        }),
        attachments: {
          get: async ({ id }: any) => {
            assert.equal(id, "fresh-id");
            return { data: { data: Buffer.from("%PDF-AT").toString("base64url") } };
          },
        },
      },
    },
  } as any,
});

const nc = new Nextcloud({ url: BASE + "/", user: USER, appPassword: PASS }, fakeFetch);
const server = new McpServer({ name: "t", version: "0" });
registerNextcloudTools(server, nc, accounts, fakeClients);
const [ct, st] = InMemoryTransport.createLinkedPair();
const client = new Client({ name: "c", version: "0" });
await Promise.all([server.connect(st), client.connect(ct)]);
const call = async (name: string, args: any = {}) => (await client.callTool({ name, arguments: args })) as any;
const json = (r: any) => JSON.parse(r.content[0].text);

const names = (await client.listTools()).tools.map((t) => t.name).sort();
assert.deepEqual(names, ["nc_list", "nc_list_tags", "nc_mkdir", "nc_move", "nc_read", "nc_rename", "nc_save_attachment", "nc_search", "nc_tag"]);

// list
let r = json(await call("nc_list", { path: "/Inbox" }));
assert.equal(r.count, 4);
assert.equal(r.entries[0].name, "IMG_0001.jpg"); // newest first
const pdf = r.entries.find((e: any) => e.name === "statement & notes.pdf");
assert.equal(pdf.path, "/Inbox/statement & notes.pdf");
assert.equal(pdf.contentType, "application/pdf");
assert.match(pdf.link, /^https:\/\/cloud\.test\/index\.php\/f\/\d+$/);
assert.equal(r.folder.path, "/Inbox");

// read: small image inline, big image via preview, text, pdf with no preview
let raw = await call("nc_read", { path: "/Inbox/IMG_0001.jpg" });
assert.equal(raw.content[1].type, "image");
assert.equal(Buffer.from(raw.content[1].data, "base64").toString(), "JPEGDATA");
raw = await call("nc_read", { path: "/Inbox/big photo.jpg" });
assert.equal(raw.content[2].type, "image");
assert.equal(Buffer.from(raw.content[2].data, "base64").toString(), "PREVIEWPNG");
raw = await call("nc_read", { path: "/Inbox/note.txt" });
assert.equal(raw.content[1].text, "Water bill due Jan 15");
raw = await call("nc_read", { path: "/Inbox/statement & notes.pdf" });
assert.ok(raw.content.some((c: any) => c.type === "resource" && c.resource.mimeType === "application/pdf"));
assert.ok(raw.content.some((c: any) => c.type === "text" && /No page preview/.test(c.text)));
raw = await call("nc_read", { path: "/Inbox" });
assert.equal(raw.isError, true);

// search
r = json(await call("nc_search", { name: "statement &", under: "/Inbox" }));
assert.equal(r.count, 1);
r = json(await call("nc_search", { contentType: "image/", under: "/Inbox" }));
assert.equal(r.count, 2);
assert.equal((await call("nc_search", { under: "/Inbox" })).isError, true);

// mkdir with parents, idempotent
r = json(await call("nc_mkdir", { path: "/Finance/Statements/2026" }));
assert.deepEqual(r.created, ["/Finance", "/Finance/Statements", "/Finance/Statements/2026"]);
r = json(await call("nc_mkdir", { path: "/Finance/Statements/2026" }));
assert.deepEqual(r.created, []);

// move into a new folder (parents made), no overwrite
r = json(await call("nc_move", { from: "/Inbox/statement & notes.pdf", to: "/Finance/Statements/2026/2026-12-15 BofA statement.pdf" }));
assert.equal(r.to, "/Finance/Statements/2026/2026-12-15 BofA statement.pdf");
assert.ok(fs.has("/Finance/Statements/2026/2026-12-15 BofA statement.pdf"));
add("/Inbox/dup.txt", { type: "file", bytes: Buffer.from("x"), ct: "text/plain" });
add("/Finance/dup.txt", { type: "file", bytes: Buffer.from("y"), ct: "text/plain" });
raw = await call("nc_move", { from: "/Inbox/dup.txt", to: "/Finance/dup.txt" });
assert.equal(raw.isError, true);
assert.match(raw.content[0].text, /Already exists/);
assert.equal(fs.get("/Finance/dup.txt")!.bytes!.toString(), "y");
raw = await call("nc_move", { from: "/Finance", to: "/Finance/Sub" });
assert.equal(raw.isError, true);
raw = await call("nc_move", { from: "/Inbox/../x", to: "/y" });
assert.equal(raw.isError, true);

// rename
r = json(await call("nc_rename", { path: "/Inbox/note.txt", newName: "2026-12-26 water bill note.txt" }));
assert.equal(r.to, "/Inbox/2026-12-26 water bill note.txt");

// tags: reuse existing (case-insensitive), create new, remove
r = json(await call("nc_tag", { path: "/Inbox/IMG_0001.jpg", add: ["waites wharf", "Needs Ron"] }));
assert.deepEqual(r.createdTags, ["Needs Ron"]);
assert.deepEqual(r.tags.sort(), ["Needs Ron", "Waites Wharf"]);
r = json(await call("nc_tag", { path: "/Inbox/IMG_0001.jpg", add: ["Waites Wharf"], remove: ["Needs Ron"] }));
assert.deepEqual(r.tags, ["Waites Wharf"]);
r = json(await call("nc_list_tags"));
assert.equal(r.length, 2);

// save a Gmail attachment, matched by name even if the attachmentId changed; name collision gets a suffix
r = json(await call("nc_save_attachment", { account: "main", messageId: "m1", attachmentId: "stale-id", filename: "Invoice 4411.pdf" }));
assert.equal(r.saved.path, "/Inbox/Invoice 4411.pdf");
assert.equal(fs.get("/Inbox/Invoice 4411.pdf")!.bytes!.toString(), "%PDF-AT");
r = json(await call("nc_save_attachment", { account: "main", messageId: "m1", filename: "Invoice 4411.pdf" }));
assert.equal(r.saved.path, "/Inbox/Invoice 4411 (2).pdf");
r = json(await call("nc_save_attachment", { account: "main", messageId: "m1", filename: "Invoice 4411.pdf", folder: "/Home/Landscaping", saveAs: "2026-12-11 Green Land invoice.pdf" }));
assert.equal(r.saved.path, "/Home/Landscaping/2026-12-11 Green Land invoice.pdf");
assert.equal((await call("nc_save_attachment", { account: "main", messageId: "m1", filename: "nope.pdf" })).isError, true);

// root confinement: with NEXTCLOUD_ROOT=/Filing, paths are relative to it and stay inside it
calls.length = 0;
add("/Filing", { type: "folder" });
add("/Filing/Inbox", { type: "folder" });
const scoped = new Nextcloud({ url: BASE, user: USER, appPassword: PASS, root: "/Filing" }, fakeFetch);
const l = await scoped.list("/Inbox");
assert.equal(l.folder.path, "/Inbox");
assert.ok(calls[0].includes(`${FILES}/Filing/Inbox`));
assert.equal(scoped.abs("/"), "/Filing");

// wrong password surfaces as a clear error
const bad = new Nextcloud({ url: BASE, user: USER, appPassword: PASS }, async () => res(401));
await assert.rejects(() => bad.list("/"), /rejected the login/);

console.log("nextcloud ok\nALL OK");
process.exit(0);
