import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { z } from "zod";
import type { gmail_v1 } from "googleapis";
import { type Account, type Clients, pick } from "./accounts.js";
import { fail, ok } from "./common.js";
import { cleanPath, joinPath } from "./nextcloud.js";
import { type FileStore, StoreError } from "./store.js";

type ClientFactory = (a: Account) => Clients;

const TEXT_TYPES = /^(text\/|application\/(json|xml|csv|x-yaml|yaml|javascript))/;
const IMAGE_TYPES = /^image\/(jpeg|png|gif|webp)$/;
const MAX_INLINE_IMAGE = 3_500_000; // bytes; larger photos are read as a preview instead
const MAX_INLINE_PDF = 8_000_000;

/** Characters that stores refuse or that make poor file names. */
export function safeName(name: string): string {
  const n = name
    .replace(/[\\/:*?"<>|\u0000-\u001f]/g, "-")
    .replace(/\s+/g, " ")
    .trim()
    .replace(/^\.+/, "");
  if (!n) throw new Error("File name is empty after cleaning");
  if (n.length > 200) throw new Error("File name is longer than 200 characters");
  return n;
}

/** "a.pdf" → "a (2).pdf" */
export function withSuffix(name: string, n: number) {
  const dot = name.lastIndexOf(".");
  return dot > 0 ? `${name.slice(0, dot)} (${n})${name.slice(dot)}` : `${name} (${n})`;
}

export function parentOf(p: string) {
  const c = cleanPath(p);
  return c.slice(0, c.lastIndexOf("/")) || "/";
}

function findPart(
  part: gmail_v1.Schema$MessagePart | undefined,
  match: (p: gmail_v1.Schema$MessagePart) => boolean,
): gmail_v1.Schema$MessagePart | undefined {
  if (!part) return undefined;
  if (part.filename && part.body?.attachmentId && match(part)) return part;
  for (const c of part.parts ?? []) {
    const f = findPart(c, match);
    if (f) return f;
  }
  return undefined;
}

/**
 * Register the filing tools for one store under a name prefix (nc_list, drive_list, ...).
 * Same tool shape for every store, so filing can move between stores with little change. No delete tool.
 */
export function registerStoreTools(
  server: McpServer,
  store: FileStore,
  prefix: string,
  accounts: Account[],
  make: ClientFactory,
) {
  const S = store.label;
  const t = (name: string) => `${prefix}_${name}`;
  const exists = (e: unknown) => e instanceof StoreError && e.status === 412;

  server.registerTool(
    t("list"),
    {
      description: `List a ${S} folder: name, path, type, size, content type, modified time, id, tags and a web link for each item. Folders first, then newest files. Paths start at the filing root ("/").`,
      inputSchema: { path: z.string().default("/").describe("Folder path, e.g. /Inbox") },
      annotations: { readOnlyHint: true },
    },
    async ({ path }) => {
      try {
        const { folder, entries } = await store.list(path);
        entries.sort((a, b) =>
          a.type !== b.type ? (a.type === "folder" ? -1 : 1) : (b.modified ?? "").localeCompare(a.modified ?? ""),
        );
        return ok({ folder, count: entries.length, entries });
      } catch (e) {
        return fail(e);
      }
    },
  );

  server.registerTool(
    t("search"),
    {
      description: `Search ${S} files (not folders) by part of the file name, content type prefix (e.g. image/, application/pdf) and/or modified after a date, under a folder. Newest first.`,
      inputSchema: {
        name: z.string().optional().describe("Part of the file name, case-insensitive"),
        under: z.string().default("/").describe("Folder to search in, recursively"),
        contentType: z.string().optional(),
        modifiedAfter: z.string().optional().describe("Date or date-time, e.g. 2026-12-01"),
        limit: z.number().int().min(1).max(500).default(50),
      },
      annotations: { readOnlyHint: true },
    },
    async (args) => {
      try {
        if (!args.name && !args.contentType && !args.modifiedAfter) {
          throw new Error(`Give at least one of name, contentType or modifiedAfter (use ${t("list")} to browse a folder)`);
        }
        if (args.modifiedAfter && isNaN(new Date(args.modifiedAfter).getTime())) {
          throw new Error("modifiedAfter must be a date, e.g. 2026-12-01");
        }
        const results = await store.search(args);
        return ok({ count: results.length, results });
      } catch (e) {
        return fail(e);
      }
    },
  );

  server.registerTool(
    t("read"),
    {
      description: `Read one ${S} file so you can see what it is. Text files come back as text; photos and scans as an image (large photos are downscaled); PDFs as the document plus a page-1 preview when one can be made.`,
      inputSchema: {
        path: z.string(),
        maxChars: z.number().int().min(100).max(200_000).default(30_000).describe("Text files only"),
        previewSize: z.number().int().min(256).max(2048).default(1600).describe("Longest side in pixels for previews"),
      },
      annotations: { readOnlyHint: true },
    },
    async ({ path, maxChars, previewSize }) => {
      try {
        const e = await store.stat(path);
        if (e.type === "folder") throw new Error(`${e.path} is a folder; use ${t("list")}`);
        const meta = { type: "text" as const, text: JSON.stringify(e, null, 2) };
        const ct = (e.contentType ?? "").toLowerCase();

        if (TEXT_TYPES.test(ct)) {
          const { bytes } = await store.download(path);
          const text = bytes.toString("utf8");
          return {
            content: [
              meta,
              { type: "text" as const, text: text.slice(0, maxChars) + (text.length > maxChars ? `\n…[truncated, ${text.length} chars total]` : "") },
            ],
          };
        }

        if (ct.startsWith("image/")) {
          if (IMAGE_TYPES.test(ct) && e.size <= MAX_INLINE_IMAGE) {
            const { bytes } = await store.download(path);
            return { content: [meta, { type: "image" as const, data: bytes.toString("base64"), mimeType: ct }] };
          }
          const p = await store.preview(e, previewSize);
          if (!p) throw new Error("Image is too large to send and no preview could be made; open it with the link");
          return {
            content: [
              meta,
              { type: "text" as const, text: `Downscaled preview (original ${e.size} bytes, ${ct}).` },
              { type: "image" as const, data: p.bytes.toString("base64"), mimeType: p.contentType },
            ],
          };
        }

        if (ct === "application/pdf") {
          const content: any[] = [meta];
          const p = await store.preview(e, previewSize);
          if (p) {
            content.push({ type: "text", text: "Page 1 preview:" });
            content.push({ type: "image", data: p.bytes.toString("base64"), mimeType: p.contentType });
          } else {
            content.push({ type: "text", text: "No page preview is available for this PDF." });
          }
          if (e.size <= MAX_INLINE_PDF) {
            const { bytes } = await store.download(path);
            content.push({
              type: "resource",
              resource: { uri: e.link ?? `file:${e.path}`, mimeType: "application/pdf", blob: bytes.toString("base64") },
            });
          } else {
            content.push({ type: "text", text: `PDF is ${e.size} bytes, too large to send whole; open it with the link.` });
          }
          return { content };
        }

        return {
          content: [meta, { type: "text" as const, text: `No reader for ${ct || "this type"}; filing can still go by name and metadata.` }],
        };
      } catch (e) {
        return fail(e);
      }
    },
  );

  server.registerTool(
    t("mkdir"),
    {
      description: `Create a ${S} folder. With parents=true (default) missing parent folders are created and an existing folder is not an error.`,
      inputSchema: { path: z.string(), parents: z.boolean().default(true) },
    },
    async ({ path, parents }) => {
      try {
        const created = await store.mkdir(path, parents);
        return ok({ path: cleanPath(path), created });
      } catch (e) {
        return fail(e);
      }
    },
  );

  const moveImpl = async (from: string, to: string, overwrite: boolean, createParents: boolean) => {
    const src = cleanPath(from);
    const dst = cleanPath(to);
    if (src === "/" || dst === "/") throw new Error("Cannot move the root folder");
    if (dst === src || dst.startsWith(src + "/")) throw new Error("Cannot move a folder into itself");
    if (overwrite && !store.canOverwrite) throw new Error(`${S} moves never replace an existing item; pick another name`);
    const before = await store.stat(src);
    if (createParents) await store.mkdir(parentOf(dst), true);
    await store.move(src, dst, overwrite);
    const moved = await store.stat(dst);
    return { from: before.path, to: moved.path, item: moved };
  };

  server.registerTool(
    t("move"),
    {
      description: `Move (and optionally rename) a ${S} file or folder. \`to\` is the full new path including the name. Fails if the target exists${store.canOverwrite ? " unless overwrite=true" : ""}. Missing target folders are created by default.`,
      inputSchema: {
        from: z.string(),
        to: z.string(),
        overwrite: z.boolean().default(false),
        createParents: z.boolean().default(true),
      },
      annotations: { destructiveHint: false },
    },
    async ({ from, to, overwrite, createParents }) => {
      try {
        return ok(await moveImpl(from, to, overwrite, createParents));
      } catch (e) {
        if (exists(e)) return fail(new Error("Already exists: pick another name"));
        return fail(e);
      }
    },
  );

  server.registerTool(
    t("rename"),
    {
      description: `Rename a ${S} file or folder in place (same folder, new name). Fails if the new name is taken.`,
      inputSchema: { path: z.string(), newName: z.string() },
    },
    async ({ path, newName }) => {
      try {
        const name = safeName(newName);
        return ok(await moveImpl(path, joinPath(parentOf(path), name), false, false));
      } catch (e) {
        if (exists(e)) return fail(new Error("Already exists: pick another name"));
        return fail(e);
      }
    },
  );

  server.registerTool(
    t("list_tags"),
    {
      description: `List the tags in use in ${S}.`,
      annotations: { readOnlyHint: true },
    },
    async () => {
      try {
        return ok(await store.listTags());
      } catch (e) {
        return fail(e);
      }
    },
  );

  server.registerTool(
    t("tag"),
    {
      description: `Add and/or remove tags on a ${S} file or folder. Missing tags are created. Returns the item's tags afterwards.`,
      inputSchema: {
        path: z.string(),
        add: z.array(z.string().min(1).max(64)).default([]),
        remove: z.array(z.string().min(1).max(64)).default([]),
      },
    },
    async ({ path, add, remove }) => {
      try {
        const r = await store.setTags(path, add, remove);
        return ok({ path: cleanPath(path), tags: r.tags, createdTags: r.created });
      } catch (e) {
        return fail(e);
      }
    },
  );

  server.registerTool(
    t("save_attachment"),
    {
      description: `Copy a Gmail attachment from one of the hub's accounts into a ${S} folder (default /Inbox). Identify it by attachmentId or by filename (from get_message). If the name is taken, ' (2)', ' (3)'... is added${store.canOverwrite ? " unless overwrite=true" : ""}.`,
      inputSchema: {
        account: z.string().describe("Account alias or email"),
        messageId: z.string(),
        attachmentId: z.string().optional(),
        filename: z.string().optional().describe("Attachment's file name as Gmail shows it"),
        folder: z.string().default("/Inbox"),
        saveAs: z.string().optional().describe("New file name; defaults to the attachment's own name"),
        overwrite: z.boolean().default(false),
      },
    },
    async ({ account, messageId, attachmentId, filename, folder, saveAs, overwrite }) => {
      try {
        if (!attachmentId && !filename) throw new Error("Give attachmentId or filename");
        if (overwrite && !store.canOverwrite) throw new Error(`${S} saves never replace an existing file`);
        const { gmail } = make(pick(accounts, [account])[0]);
        const msg = await gmail.users.messages.get({ userId: "me", id: messageId, format: "full" });
        // Gmail attachment ids are not stable between fetches, so prefer matching by name.
        const part =
          (filename && findPart(msg.data.payload, (p) => p.filename === filename)) ||
          (attachmentId && findPart(msg.data.payload, (p) => p.body?.attachmentId === attachmentId)) ||
          undefined;
        if (!part) throw new Error("No such attachment on that message");
        const a = await gmail.users.messages.attachments.get({ userId: "me", messageId, id: part.body!.attachmentId! });
        const bytes = Buffer.from(String(a.data.data ?? ""), "base64url");
        const base = safeName(saveAs ?? part.filename ?? "attachment");
        await store.mkdir(folder, true);
        let name = base;
        if (!overwrite) {
          for (let n = 2; await store.exists(joinPath(folder, name)); n++) {
            if (n > 50) throw new Error("Too many files with this name in the folder");
            name = withSuffix(base, n);
          }
        }
        const target = joinPath(folder, name);
        await store.upload(target, bytes, part.mimeType || "application/octet-stream", overwrite);
        const saved = await store.stat(target);
        return ok({ saved, fromAccount: account, messageId, bytes: bytes.length });
      } catch (e) {
        if (exists(e)) return fail(new Error("A file with that name already exists"));
        return fail(e);
      }
    },
  );
}
