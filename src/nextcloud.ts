import { XMLParser } from "fast-xml-parser";
import { type FileStore, type StoreEntry, type StoreSearch, StoreError } from "./store.js";

/**
 * Minimal Nextcloud client over WebDAV (files, search, system tags) and the preview endpoint.
 * Auth is HTTP Basic with a Nextcloud app password (Settings → Security → Devices & sessions).
 */
export interface NextcloudConfig {
  url: string; // e.g. https://cloud.example.com (no trailing slash needed)
  user: string;
  appPassword: string;
  /** Optional folder the tools are confined to, e.g. "/Filing". Default "/" (the user's whole drive). */
  root?: string;
}

export type FetchLike = (url: string, init: { method: string; headers: Record<string, string>; body?: any }) => Promise<{
  status: number;
  ok: boolean;
  headers: { get(name: string): string | null };
  text(): Promise<string>;
  arrayBuffer(): Promise<ArrayBuffer>;
}>;

export interface NcEntry {
  path: string; // relative to the configured root, always starting with "/"
  name: string;
  type: "file" | "folder";
  size: number;
  contentType?: string;
  modified?: string; // ISO
  fileId?: number;
  etag?: string;
  tags?: string[];
}

export function loadNextcloudConfig(env = process.env): NextcloudConfig | undefined {
  const url = env.NEXTCLOUD_URL?.trim();
  const user = env.NEXTCLOUD_USER?.trim();
  const appPassword = env.NEXTCLOUD_APP_PASSWORD?.trim();
  if (!url && !user && !appPassword) return undefined;
  if (!url || !user || !appPassword) {
    throw new Error("Set all of NEXTCLOUD_URL, NEXTCLOUD_USER and NEXTCLOUD_APP_PASSWORD, or none of them.");
  }
  if (!/^https:\/\//i.test(url)) throw new Error("NEXTCLOUD_URL must start with https://");
  return { url, user, appPassword, root: env.NEXTCLOUD_ROOT?.trim() || "/" };
}

/** Normalise a user-supplied path to "/a/b". Rejects "..", empty segments are dropped, backslashes refused. */
export function cleanPath(p: string): string {
  if (typeof p !== "string") throw new Error("path must be a string");
  if (p.includes("\\") || p.includes("\0")) throw new Error(`Invalid path: ${p}`);
  const parts = p.split("/").filter((s) => s !== "" && s !== ".");
  if (parts.some((s) => s === "..")) throw new Error(`Path may not contain "..": ${p}`);
  return "/" + parts.join("/");
}

export function joinPath(a: string, b: string) {
  return cleanPath(`${a}/${b}`);
}

const parser = new XMLParser({
  ignoreAttributes: true,
  removeNSPrefix: true,
  parseTagValue: false,
  isArray: (name) => name === "response" || name === "propstat" || name === "system-tag",
});

const PROPS = `<d:getlastmodified/><d:getcontentlength/><d:getcontenttype/><d:resourcetype/><d:getetag/>
<oc:fileid/><oc:size/><nc:system-tags/>`;
const NS = `xmlns:d="DAV:" xmlns:oc="http://owncloud.org/ns" xmlns:nc="http://nextcloud.org/ns"`;

export class NextcloudError extends Error {
  constructor(message: string, readonly status: number) {
    super(message);
  }
}

export class Nextcloud {
  readonly base: string;
  readonly root: string;
  private auth: string;
  private filesPrefix: string; // URL path of the user's files collection, e.g. /remote.php/dav/files/ron

  constructor(
    private cfg: NextcloudConfig,
    private fetchImpl: FetchLike = fetch as unknown as FetchLike,
  ) {
    this.base = cfg.url.replace(/\/+$/, "");
    this.root = cleanPath(cfg.root ?? "/");
    this.auth = "Basic " + Buffer.from(`${cfg.user}:${cfg.appPassword}`).toString("base64");
    this.filesPrefix = `/remote.php/dav/files/${encodeURIComponent(cfg.user)}`;
  }

  /** Absolute path on the server (root + relative), cleaned. */
  abs(rel: string) {
    return joinPath(this.root, rel);
  }

  /** Server absolute path → path relative to root (for output). */
  rel(absPath: string) {
    if (this.root === "/") return absPath;
    if (absPath === this.root) return "/";
    return absPath.startsWith(this.root + "/") ? absPath.slice(this.root.length) : absPath;
  }

  fileUrl(rel: string) {
    const abs = this.abs(rel);
    return this.base + this.filesPrefix + abs.split("/").map(encodeURIComponent).join("/");
  }

  /** Link that opens the file or folder in the Nextcloud web UI. */
  webLink(e: { path: string; type: "file" | "folder"; fileId?: number }) {
    const abs = this.abs(e.path);
    if (e.type === "folder") return `${this.base}/index.php/apps/files/?dir=${encodeURIComponent(abs)}`;
    if (e.fileId) return `${this.base}/index.php/f/${e.fileId}`;
    const dir = abs.slice(0, abs.lastIndexOf("/")) || "/";
    return `${this.base}/index.php/apps/files/?dir=${encodeURIComponent(dir)}`;
  }

  private async req(method: string, url: string, headers: Record<string, string> = {}, body?: any) {
    const res = await this.fetchImpl(url, {
      method,
      headers: { Authorization: this.auth, "OCS-APIRequest": "true", ...headers },
      body,
    });
    if (!res.ok && res.status !== 207) {
      let detail = "";
      try {
        const t = await res.text();
        const m = t.match(/<s:message>([^<]*)<\/s:message>/);
        detail = m ? `: ${m[1]}` : "";
      } catch {}
      const why =
        res.status === 401
          ? "Nextcloud rejected the login (check NEXTCLOUD_USER and the app password)"
          : res.status === 404
            ? "Not found"
            : res.status === 412
              ? "Already exists (set overwrite to replace it)"
              : `Nextcloud returned HTTP ${res.status}`;
      throw new NextcloudError(why + detail, res.status);
    }
    return res;
  }

  private parseMultistatus(xml: string): NcEntry[] {
    const doc = parser.parse(xml);
    const responses: any[] = doc?.multistatus?.response ?? [];
    const out: NcEntry[] = [];
    for (const r of responses) {
      const href: string = String(r.href ?? "");
      const urlPath = href.replace(/^https?:\/\/[^/]+/, "");
      const prefixAt = urlPath.indexOf(this.filesPrefix);
      if (prefixAt < 0) continue;
      const absPath = cleanPath(
        decodeURIComponent(urlPath.slice(prefixAt + this.filesPrefix.length)).replace(/\/$/, "") || "/",
      );
      const ok = (r.propstat ?? []).find((ps: any) => String(ps.status ?? "").includes(" 200 "));
      const p = ok?.prop ?? {};
      const isFolder = p.resourcetype && typeof p.resourcetype === "object" && "collection" in p.resourcetype;
      const tagsRaw = p["system-tags"]?.["system-tag"];
      const tags = Array.isArray(tagsRaw) ? tagsRaw.map((t: any) => String(typeof t === "object" ? t["#text"] ?? "" : t)).filter(Boolean) : [];
      const rel = this.rel(absPath);
      const entry: NcEntry = {
        path: rel,
        name: rel === "/" ? "/" : rel.slice(rel.lastIndexOf("/") + 1),
        type: isFolder ? "folder" : "file",
        size: Number(p.size ?? p.getcontentlength ?? 0),
      };
      if (!isFolder && p.getcontenttype) entry.contentType = String(p.getcontenttype);
      if (p.getlastmodified) {
        const d = new Date(String(p.getlastmodified));
        if (!isNaN(d.getTime())) entry.modified = d.toISOString();
      }
      if (p.fileid) entry.fileId = Number(p.fileid);
      if (p.getetag) entry.etag = String(p.getetag).replace(/"/g, "");
      if (tags.length) entry.tags = tags;
      out.push(entry);
    }
    return out;
  }

  /** List a folder (depth 1) or stat a single file. The first entry is the item itself. */
  async propfind(rel: string, depth: 0 | 1): Promise<NcEntry[]> {
    const body = `<?xml version="1.0"?><d:propfind ${NS}><d:prop>${PROPS}</d:prop></d:propfind>`;
    const res = await this.req("PROPFIND", this.fileUrl(rel), { Depth: String(depth), "Content-Type": "application/xml" }, body);
    return this.parseMultistatus(await res.text());
  }

  async stat(rel: string): Promise<NcEntry> {
    const [e] = await this.propfind(rel, 0);
    if (!e) throw new NextcloudError("Not found", 404);
    return e;
  }

  async exists(rel: string): Promise<boolean> {
    try {
      await this.stat(rel);
      return true;
    } catch (e) {
      if (e instanceof NextcloudError && e.status === 404) return false;
      throw e;
    }
  }

  async list(rel: string): Promise<{ folder: NcEntry; entries: NcEntry[] }> {
    const all = await this.propfind(rel, 1);
    const target = this.rel(this.abs(rel));
    const folder = all.find((e) => e.path === target) ?? all[0];
    const entries = all.filter((e) => e !== folder);
    return { folder, entries };
  }

  /** WebDAV SEARCH (Nextcloud basicsearch): filename LIKE, optional content type prefix and modified-after. */
  async search(opts: { name?: string; under?: string; contentType?: string; modifiedAfter?: string; limit: number }) {
    const xmlEsc = (s: string) => s.replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&apos;" })[c]!);
    const conds: string[] = [];
    if (opts.name) conds.push(`<d:like><d:prop><d:displayname/></d:prop><d:literal>%${xmlEsc(opts.name)}%</d:literal></d:like>`);
    if (opts.contentType) conds.push(`<d:like><d:prop><d:getcontenttype/></d:prop><d:literal>${xmlEsc(opts.contentType)}%</d:literal></d:like>`);
    if (opts.modifiedAfter) {
      const d = new Date(opts.modifiedAfter);
      if (isNaN(d.getTime())) throw new Error("modifiedAfter must be a date, e.g. 2026-12-01");
      conds.push(`<d:gt><d:prop><d:getlastmodified/></d:prop><d:literal>${d.toISOString()}</d:literal></d:gt>`);
    }
    conds.push(`<d:not><d:is-collection/></d:not>`);
    const where = conds.length === 1 ? conds[0] : `<d:and>${conds.join("")}</d:and>`;
    const scopeAbs = this.abs(opts.under ?? "/");
    const scope = `/files/${xmlEsc(this.cfg.user)}${scopeAbs === "/" ? "" : xmlEsc(scopeAbs)}`;
    const body = `<?xml version="1.0" encoding="UTF-8"?>
<d:searchrequest ${NS}><d:basicsearch>
<d:select><d:prop>${PROPS}</d:prop></d:select>
<d:from><d:scope><d:href>${scope}</d:href><d:depth>infinity</d:depth></d:scope></d:from>
<d:where>${where}</d:where>
<d:orderby><d:order><d:prop><d:getlastmodified/></d:prop><d:descending/></d:order></d:orderby>
<d:limit><d:nresults>${opts.limit}</d:nresults></d:limit>
</d:basicsearch></d:searchrequest>`;
    const res = await this.req("SEARCH", `${this.base}/remote.php/dav/`, { "Content-Type": "text/xml" }, body);
    return this.parseMultistatus(await res.text());
  }

  async download(rel: string): Promise<{ bytes: Buffer; contentType: string }> {
    const res = await this.req("GET", this.fileUrl(rel));
    const bytes = Buffer.from(await res.arrayBuffer());
    return { bytes, contentType: res.headers.get("content-type")?.split(";")[0] ?? "application/octet-stream" };
  }

  /** Server-rendered preview (PNG/JPEG) of an image or, if the server supports it, the first page of a PDF. */
  async preview(fileId: number, size: number): Promise<{ bytes: Buffer; contentType: string }> {
    const url = `${this.base}/index.php/core/preview?fileId=${fileId}&x=${size}&y=${size}&a=1&forceIcon=0`;
    const res = await this.req("GET", url);
    const contentType = res.headers.get("content-type")?.split(";")[0] ?? "image/png";
    return { bytes: Buffer.from(await res.arrayBuffer()), contentType };
  }

  async upload(rel: string, bytes: Buffer, contentType: string, overwrite: boolean) {
    const headers: Record<string, string> = { "Content-Type": contentType };
    if (!overwrite) headers["If-None-Match"] = "*";
    await this.req("PUT", this.fileUrl(rel), headers, bytes);
  }

  async mkdir(rel: string, parents: boolean): Promise<string[]> {
    const target = cleanPath(rel);
    const created: string[] = [];
    const steps = parents
      ? target.split("/").filter(Boolean).map((_, i, a) => "/" + a.slice(0, i + 1).join("/"))
      : [target];
    for (const step of steps) {
      if (parents && (await this.exists(step))) continue;
      await this.req("MKCOL", this.fileUrl(step));
      created.push(step);
    }
    return created;
  }

  async move(from: string, to: string, overwrite: boolean) {
    const src = cleanPath(from);
    const dst = cleanPath(to);
    if (src === "/" || dst === "/") throw new Error("Cannot move the root folder");
    if (dst === src || dst.startsWith(src + "/")) throw new Error("Cannot move a folder into itself");
    await this.req("MOVE", this.fileUrl(src), { Destination: this.fileUrl(dst), Overwrite: overwrite ? "T" : "F" });
  }

  // ---------- system tags ----------

  async listTags(): Promise<{ id: number; name: string }[]> {
    const body = `<?xml version="1.0"?><d:propfind ${NS}><d:prop><oc:id/><oc:display-name/><oc:user-visible/><oc:user-assignable/></d:prop></d:propfind>`;
    const res = await this.req("PROPFIND", `${this.base}/remote.php/dav/systemtags/`, { Depth: "1", "Content-Type": "application/xml" }, body);
    const doc = parser.parse(await res.text());
    const out: { id: number; name: string }[] = [];
    for (const r of doc?.multistatus?.response ?? []) {
      const ok = (r.propstat ?? []).find((ps: any) => String(ps.status ?? "").includes(" 200 "));
      const p = ok?.prop;
      if (p?.id && p["display-name"] != null) out.push({ id: Number(p.id), name: String(p["display-name"]) });
    }
    return out;
  }

  async createTag(name: string): Promise<number> {
    const res = await this.req(
      "POST",
      `${this.base}/remote.php/dav/systemtags/`,
      { "Content-Type": "application/json" },
      JSON.stringify({ name, userVisible: true, userAssignable: true, canAssign: true }),
    );
    const loc = res.headers.get("content-location") ?? "";
    const id = Number(loc.replace(/\/$/, "").split("/").pop());
    if (!id) throw new Error(`Created tag "${name}" but Nextcloud returned no id`);
    return id;
  }

  async assignTag(fileId: number, tagId: number) {
    try {
      await this.req("PUT", `${this.base}/remote.php/dav/systemtags-relations/files/${fileId}/${tagId}`);
    } catch (e) {
      if (e instanceof NextcloudError && e.status === 409) return; // already assigned
      throw e;
    }
  }

  async unassignTag(fileId: number, tagId: number) {
    try {
      await this.req("DELETE", `${this.base}/remote.php/dav/systemtags-relations/files/${fileId}/${tagId}`);
    } catch (e) {
      if (e instanceof NextcloudError && e.status === 404) return;
      throw e;
    }
  }
}

/** Nextcloud as a generic FileStore for the filing tools. */
export class NextcloudStore implements FileStore {
  readonly label = "Nextcloud";
  readonly canOverwrite = true;
  constructor(readonly nc: Nextcloud) {}

  private out(e: NcEntry): StoreEntry {
    const { fileId, etag, ...rest } = e;
    return { ...rest, ...(fileId ? { id: String(fileId) } : {}), link: this.nc.webLink(e) };
  }
  private wrap<T>(p: Promise<T>): Promise<T> {
    return p.catch((e) => {
      throw e instanceof NextcloudError ? new StoreError(e.message, e.status) : e;
    });
  }
  async stat(path: string) {
    return this.out(await this.wrap(this.nc.stat(path)));
  }
  exists(path: string) {
    return this.wrap(this.nc.exists(path));
  }
  async list(path: string) {
    const { folder, entries } = await this.wrap(this.nc.list(path));
    return { folder: this.out(folder), entries: entries.map((e) => this.out(e)) };
  }
  async search(opts: StoreSearch) {
    return (await this.wrap(this.nc.search(opts))).map((e) => this.out(e));
  }
  download(path: string) {
    return this.wrap(this.nc.download(path));
  }
  async preview(entry: StoreEntry, size: number) {
    if (!entry.id) return undefined;
    try {
      const p = await this.nc.preview(Number(entry.id), size);
      return p.contentType.startsWith("image/") ? p : undefined;
    } catch {
      return undefined;
    }
  }
  upload(path: string, bytes: Buffer, contentType: string, overwrite: boolean) {
    return this.wrap(this.nc.upload(path, bytes, contentType, overwrite));
  }
  mkdir(path: string, parents: boolean) {
    return this.wrap(this.nc.mkdir(path, parents));
  }
  move(from: string, to: string, overwrite: boolean) {
    return this.wrap(this.nc.move(from, to, overwrite));
  }
  async listTags() {
    return (await this.wrap(this.nc.listTags())).map((t) => t.name);
  }
  async setTags(path: string, add: string[], remove: string[]) {
    const item = await this.wrap(this.nc.stat(path));
    if (!item.fileId) throw new Error("Nextcloud returned no fileId for this item");
    const tags = await this.wrap(this.nc.listTags());
    const byName = new Map(tags.map((t) => [t.name.toLowerCase(), t.id]));
    const created: string[] = [];
    for (const name of add) {
      let id = byName.get(name.toLowerCase());
      if (!id) {
        id = await this.wrap(this.nc.createTag(name));
        byName.set(name.toLowerCase(), id);
        created.push(name);
      }
      await this.wrap(this.nc.assignTag(item.fileId, id));
    }
    for (const name of remove) {
      const id = byName.get(name.toLowerCase());
      if (id) await this.wrap(this.nc.unassignTag(item.fileId, id));
    }
    const after = await this.wrap(this.nc.stat(path));
    return { tags: after.tags ?? [], created };
  }
}
