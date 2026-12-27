import { Readable } from "node:stream";
import type { drive_v3 } from "googleapis";
import { cleanPath, joinPath } from "./nextcloud.js";
import { type FileStore, type StoreEntry, type StoreSearch, StoreError } from "./store.js";

const FOLDER = "application/vnd.google-apps.folder";
const FIELDS = "id,name,mimeType,size,modifiedTime,properties,webViewLink,thumbnailLink,parents";
const TAGS_MAX = 110; // Drive allows 124 bytes for key+value of one property

/** Escape a value for a Drive query string literal. */
export const q = (s: string) => `'${s.replace(/\\/g, "\\\\").replace(/'/g, "\\'")}'`;

type F = drive_v3.Schema$File;
type FetchBytes = (url: string, headers: Record<string, string>) => Promise<{ ok: boolean; contentType: string; bytes: Buffer }>;

export interface DriveStoreOptions {
  drive: drive_v3.Drive;
  /** Name of the top folder in My Drive that holds the filing tree. Created if missing. */
  rootName: string;
  /** Label for tool descriptions, e.g. "Google Drive (main)". */
  label: string;
  /** Access token for thumbnail fetches. */
  token?: () => Promise<string | undefined>;
  fetchBytes?: FetchBytes;
}

const defaultFetch: FetchBytes = async (url, headers) => {
  const r = await fetch(url, { headers });
  return { ok: r.ok, contentType: r.headers.get("content-type")?.split(";")[0] ?? "", bytes: Buffer.from(await r.arrayBuffer()) };
};

/**
 * Google Drive as a FileStore. Paths are resolved by folder names under one top folder,
 * so the same paths and tool calls work as on Nextcloud. Tags live in the file's public
 * "tags" property. Nothing is ever trashed or replaced.
 */
export class DriveStore implements FileStore {
  readonly label: string;
  readonly canOverwrite = false;
  private drive: drive_v3.Drive;
  private rootName: string;
  private rootIdP?: Promise<string>;
  private folders = new Map<string, { name: string; parents: string[] }>();

  constructor(private o: DriveStoreOptions) {
    this.drive = o.drive;
    this.rootName = o.rootName;
    this.label = o.label;
  }

  private rootId(): Promise<string> {
    this.rootIdP ??= (async () => {
      const r = await this.drive.files.list({
        q: `'root' in parents and name = ${q(this.rootName)} and mimeType = '${FOLDER}' and trashed = false`,
        fields: "files(id)",
        orderBy: "createdTime",
        pageSize: 1,
      });
      const found = r.data.files?.[0]?.id;
      if (found) return found;
      const c = await this.drive.files.create({
        requestBody: { name: this.rootName, mimeType: FOLDER, parents: ["root"] },
        fields: "id",
      });
      return c.data.id!;
    })().catch((e) => {
      this.rootIdP = undefined;
      throw e;
    });
    return this.rootIdP;
  }

  private async child(parentId: string, name: string): Promise<F | undefined> {
    const r = await this.drive.files.list({
      q: `${q(parentId)} in parents and name = ${q(name)} and trashed = false`,
      fields: `files(${FIELDS})`,
      orderBy: "createdTime",
      pageSize: 10,
    });
    const files = r.data.files ?? [];
    return files.find((f) => f.mimeType === FOLDER) ?? files[0];
  }

  /** Walk a path to its Drive file. Returns undefined when any segment is missing. */
  private async resolve(path: string): Promise<F | undefined> {
    const parts = cleanPath(path).split("/").filter(Boolean);
    const root = await this.rootId();
    let cur: F = { id: root, name: this.rootName, mimeType: FOLDER };
    for (const seg of parts) {
      if (cur.mimeType !== FOLDER) return undefined;
      const next = await this.child(cur.id!, seg);
      if (!next) return undefined;
      cur = next;
    }
    if (parts.length === 0) {
      const r = await this.drive.files.get({ fileId: root, fields: FIELDS });
      cur = r.data;
    }
    return cur;
  }

  private async must(path: string): Promise<F> {
    const f = await this.resolve(path);
    if (!f) throw new StoreError(`Not found: ${cleanPath(path)}`, 404);
    return f;
  }

  private entry(f: F, path: string): StoreEntry {
    const isFolder = f.mimeType === FOLDER;
    const tags = (f.properties?.tags ?? "").split(";").map((s) => s.trim()).filter(Boolean);
    const e: StoreEntry = {
      path: cleanPath(path),
      name: path === "/" ? "/" : (f.name ?? ""),
      type: isFolder ? "folder" : "file",
      size: Number(f.size ?? 0),
    };
    if (!isFolder && f.mimeType) e.contentType = f.mimeType;
    if (f.modifiedTime) e.modified = new Date(f.modifiedTime).toISOString();
    if (f.id) e.id = f.id;
    if (tags.length) e.tags = tags;
    if (f.webViewLink) e.link = f.webViewLink;
    return e;
  }

  async stat(path: string) {
    return this.entry(await this.must(path), cleanPath(path));
  }

  async exists(path: string) {
    return Boolean(await this.resolve(path));
  }

  async list(path: string) {
    const dir = await this.must(path);
    if (dir.mimeType !== FOLDER) throw new Error(`${cleanPath(path)} is a file`);
    const files: F[] = [];
    let pageToken: string | undefined;
    do {
      const r = await this.drive.files.list({
        q: `${q(dir.id!)} in parents and trashed = false`,
        fields: `nextPageToken, files(${FIELDS})`,
        pageSize: 1000,
        pageToken,
      });
      files.push(...(r.data.files ?? []));
      pageToken = r.data.nextPageToken ?? undefined;
    } while (pageToken);
    const base = cleanPath(path);
    return { folder: this.entry(dir, base), entries: files.map((f) => this.entry(f, joinPath(base, f.name ?? ""))) };
  }

  /** Path of a file relative to the filing root, or undefined if it isn't under the root. */
  private async pathOf(f: F): Promise<string | undefined> {
    const root = await this.rootId();
    const names = [f.name ?? ""];
    let parents = f.parents ?? [];
    for (let depth = 0; depth < 30; depth++) {
      const pid = parents[0];
      if (!pid) return undefined;
      if (pid === root) return "/" + names.reverse().join("/");
      let info = this.folders.get(pid);
      if (!info) {
        try {
          const r = await this.drive.files.get({ fileId: pid, fields: "id,name,parents" });
          info = { name: r.data.name ?? "", parents: r.data.parents ?? [] };
        } catch {
          info = { name: "", parents: [] }; // not visible to us, so not under the filing root
        }
        this.folders.set(pid, info);
      }
      names.push(info.name);
      parents = info.parents;
    }
    return undefined;
  }

  async search(o: StoreSearch) {
    const conds = [`mimeType != '${FOLDER}'`, "trashed = false"];
    if (o.name) conds.push(`name contains ${q(o.name)}`);
    if (o.contentType) conds.push(`mimeType contains ${q(o.contentType)}`);
    if (o.modifiedAfter) conds.push(`modifiedTime > ${q(new Date(o.modifiedAfter).toISOString())}`);
    const under = cleanPath(o.under ?? "/");
    const out: StoreEntry[] = [];
    let pageToken: string | undefined;
    let pages = 0;
    do {
      const r = await this.drive.files.list({
        q: conds.join(" and "),
        fields: `nextPageToken, files(${FIELDS})`,
        orderBy: "modifiedTime desc",
        pageSize: 200,
        pageToken,
      });
      for (const f of r.data.files ?? []) {
        if (o.contentType && !(f.mimeType ?? "").startsWith(o.contentType)) continue;
        const p = await this.pathOf(f);
        if (!p || !(under === "/" || p.startsWith(under + "/"))) continue;
        out.push(this.entry(f, p));
        if (out.length >= o.limit) return out;
      }
      pageToken = r.data.nextPageToken ?? undefined;
    } while (pageToken && ++pages < 10);
    return out;
  }

  async download(path: string) {
    const f = await this.must(path);
    if (f.mimeType === FOLDER) throw new Error(`${cleanPath(path)} is a folder`);
    if ((f.mimeType ?? "").startsWith("application/vnd.google-apps.")) {
      const r = await this.drive.files.export({ fileId: f.id!, mimeType: "application/pdf" }, { responseType: "arraybuffer" });
      return { bytes: Buffer.from(r.data as ArrayBuffer), contentType: "application/pdf" };
    }
    const r = await this.drive.files.get({ fileId: f.id!, alt: "media" }, { responseType: "arraybuffer" });
    return { bytes: Buffer.from(r.data as unknown as ArrayBuffer), contentType: f.mimeType ?? "application/octet-stream" };
  }

  async preview(entry: StoreEntry, size: number) {
    try {
      const f = await this.must(entry.path);
      if (!f.thumbnailLink) return undefined;
      const url = /=s\d+$/.test(f.thumbnailLink) ? f.thumbnailLink.replace(/=s\d+$/, `=s${size}`) : f.thumbnailLink;
      const token = await this.o.token?.();
      const r = await (this.o.fetchBytes ?? defaultFetch)(url, token ? { Authorization: `Bearer ${token}` } : {});
      return r.ok && r.contentType.startsWith("image/") ? { bytes: r.bytes, contentType: r.contentType } : undefined;
    } catch {
      return undefined;
    }
  }

  private async folderFor(path: string): Promise<F> {
    const dir = await this.resolve(path);
    if (!dir) throw new StoreError(`Folder not found: ${cleanPath(path)}`, 409);
    if (dir.mimeType !== FOLDER) throw new Error(`${cleanPath(path)} is a file`);
    return dir;
  }

  async upload(path: string, bytes: Buffer, contentType: string, overwrite: boolean) {
    if (overwrite) throw new Error("Google Drive saves never replace an existing file");
    const p = cleanPath(path);
    const name = p.slice(p.lastIndexOf("/") + 1);
    const dir = await this.folderFor(p.slice(0, p.lastIndexOf("/")) || "/");
    if (await this.child(dir.id!, name)) throw new StoreError("Already exists", 412);
    await this.drive.files.create({
      requestBody: { name, parents: [dir.id!] },
      media: { mimeType: contentType, body: Readable.from(bytes) },
      fields: "id",
    });
  }

  async mkdir(path: string, parents: boolean) {
    const parts = cleanPath(path).split("/").filter(Boolean);
    let cur = await this.rootId();
    let curPath = "";
    const created: string[] = [];
    for (let i = 0; i < parts.length; i++) {
      curPath += "/" + parts[i];
      const existing = await this.child(cur, parts[i]);
      const last = i === parts.length - 1;
      if (existing) {
        if (existing.mimeType !== FOLDER) throw new Error(`${curPath} is a file`);
        if (last && !parents) throw new StoreError("Already exists", 405);
        cur = existing.id!;
        continue;
      }
      if (!last && !parents) throw new StoreError(`Folder not found: ${curPath}`, 409);
      const c = await this.drive.files.create({ requestBody: { name: parts[i], mimeType: FOLDER, parents: [cur] }, fields: "id" });
      cur = c.data.id!;
      created.push(curPath);
    }
    return created;
  }

  async move(from: string, to: string, overwrite: boolean) {
    if (overwrite) throw new Error("Google Drive moves never replace an existing item");
    const src = await this.must(from);
    const dst = cleanPath(to);
    const name = dst.slice(dst.lastIndexOf("/") + 1);
    const dir = await this.folderFor(dst.slice(0, dst.lastIndexOf("/")) || "/");
    if (await this.child(dir.id!, name)) throw new StoreError("Already exists", 412);
    const oldParents = (src.parents ?? []).join(",");
    await this.drive.files.update({
      fileId: src.id!,
      requestBody: { name },
      ...(oldParents.split(",").includes(dir.id!) ? {} : { addParents: dir.id!, removeParents: oldParents }),
      fields: "id",
    });
    if (src.mimeType === FOLDER) this.folders.delete(src.id!);
  }

  async listTags() {
    const seen = new Map<string, string>();
    let pageToken: string | undefined;
    do {
      const r = await this.drive.files.list({
        q: "properties has { key='tagged' and value='1' } and trashed = false",
        fields: "nextPageToken, files(properties)",
        pageSize: 1000,
        pageToken,
      });
      for (const f of r.data.files ?? []) {
        for (const tag of (f.properties?.tags ?? "").split(";").map((s) => s.trim()).filter(Boolean)) {
          if (!seen.has(tag.toLowerCase())) seen.set(tag.toLowerCase(), tag);
        }
      }
      pageToken = r.data.nextPageToken ?? undefined;
    } while (pageToken);
    return [...seen.values()].sort();
  }

  async setTags(path: string, add: string[], remove: string[]) {
    for (const t of add) if (t.includes(";")) throw new Error(`Tag may not contain ";": ${t}`);
    const f = await this.must(path);
    const known = new Set((await this.listTags()).map((t) => t.toLowerCase()));
    const current = (f.properties?.tags ?? "").split(";").map((s) => s.trim()).filter(Boolean);
    const lower = new Set(current.map((t) => t.toLowerCase()));
    for (const t of add) if (!lower.has(t.toLowerCase())) (current.push(t), lower.add(t.toLowerCase()));
    const rm = new Set(remove.map((t) => t.toLowerCase()));
    const tags = current.filter((t) => !rm.has(t.toLowerCase()));
    const value = tags.join(";");
    if (Buffer.byteLength("tags" + value) > TAGS_MAX) throw new Error("Too many tags on one item for Google Drive (about 100 characters in all)");
    await this.drive.files.update({
      fileId: f.id!,
      requestBody: { properties: { tags: tags.length ? value : null, tagged: tags.length ? "1" : null } as any },
      fields: "id",
    });
    return { tags, created: add.filter((t) => !known.has(t.toLowerCase())) };
  }
}
