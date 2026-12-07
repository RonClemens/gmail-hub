import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { z } from "zod";
import type { gmail_v1 } from "googleapis";
import { type Account, type Clients, pick } from "./accounts.js";
import { accountsArg, collectIds, fail, mapLimit, ok, perAccount } from "./common.js";
import { bodyText, buildRaw, header, mailLink } from "./mail.js";

type ClientFactory = (a: Account) => Clients;

function senderKey(from: string, by: "address" | "domain"): string {
  const m = from.match(/<([^>]+)>/);
  const addr = (m ? m[1] : from).trim().toLowerCase();
  return by === "domain" ? addr.split("@")[1] ?? addr : addr;
}

function attachments(part?: gmail_v1.Schema$MessagePart): { filename: string; mimeType: string; size: number; attachmentId: string }[] {
  const out: { filename: string; mimeType: string; size: number; attachmentId: string }[] = [];
  const walk = (p?: gmail_v1.Schema$MessagePart) => {
    if (!p) return;
    if (p.filename && p.body?.attachmentId) {
      out.push({
        filename: p.filename,
        mimeType: p.mimeType ?? "",
        size: p.body.size ?? 0,
        attachmentId: p.body.attachmentId,
      });
    }
    p.parts?.forEach(walk);
  };
  walk(part);
  return out;
}

export function registerMoreTools(server: McpServer, accounts: Account[], make: ClientFactory) {
  const one = (alias: string) => make(pick(accounts, [alias])[0]);

  // ---------- counting and aggregation ----------

  server.registerTool(
    "count_mail",
    {
      description:
        "Count messages matching a Gmail query per account. exact=true (default) pages through message ids (cheap, no bodies) up to maxCount; exact=false returns Gmail's quick estimate.",
      inputSchema: {
        query: z.string(),
        accounts: accountsArg,
        exact: z.boolean().default(true),
        maxCount: z.number().int().min(1).max(50000).default(10000),
      },
      annotations: { readOnlyHint: true },
    },
    async ({ query, accounts: sel, exact, maxCount }) => {
      try {
        const { results, errors } = await perAccount(pick(accounts, sel), async (a) => {
          const { gmail } = make(a);
          if (!exact) {
            const r = await gmail.users.messages.list({ userId: "me", q: query, maxResults: 1 });
            return { account: a.alias, estimate: r.data.resultSizeEstimate ?? 0, exact: false };
          }
          const { ids, truncated } = await collectIds(gmail, query, maxCount);
          return { account: a.alias, count: ids.length, capped: truncated, exact: true };
        });
        return ok({ query, accounts: results, errors });
      } catch (e) {
        return fail(e);
      }
    },
  );

  server.registerTool(
    "top_senders",
    {
      description:
        "Rank the most frequent senders for a Gmail query (e.g. 'in:inbox newer_than:1y') per account, by sampling up to `sample` newest messages (headers only). Reports how many were sampled versus matched.",
      inputSchema: {
        query: z.string(),
        accounts: accountsArg,
        sample: z.number().int().min(10).max(2000).default(500),
        top: z.number().int().min(1).max(50).default(15),
        by: z.enum(["address", "domain"]).default("address"),
      },
      annotations: { readOnlyHint: true },
    },
    async ({ query, accounts: sel, sample, top, by }) => {
      try {
        const { results, errors } = await perAccount(pick(accounts, sel), async (a) => {
          const { gmail } = make(a);
          const { ids, truncated } = await collectIds(gmail, query, sample);
          const froms = await mapLimit(ids, 10, async (id) => {
            const r = await gmail.users.messages.get({
              userId: "me",
              id,
              format: "metadata",
              metadataHeaders: ["From"],
            });
            return header(r.data, "From");
          });
          const counts = new Map<string, number>();
          for (const f of froms) {
            if (!f) continue;
            const k = senderKey(f, by);
            counts.set(k, (counts.get(k) ?? 0) + 1);
          }
          const ranked = [...counts.entries()].sort((x, y) => y[1] - x[1]).slice(0, top);
          return {
            account: a.alias,
            sampled: ids.length,
            moreMatchesExist: truncated,
            top: ranked.map(([sender, count]) => ({ sender, count })),
          };
        });
        return ok({ query, by, accounts: results, errors });
      } catch (e) {
        return fail(e);
      }
    },
  );

  // ---------- reading ----------

  server.registerTool(
    "get_message",
    {
      description: "Read one message in full (plain-text body, headers, attachment list) from one account.",
      inputSchema: {
        account: z.string(),
        messageId: z.string(),
        maxChars: z.number().int().min(1000).max(200000).default(30000).describe("Max characters of body text"),
        offset: z.number().int().min(0).default(0).describe("Start reading at this character, to continue a long email"),
      },
      annotations: { readOnlyHint: true },
    },
    async ({ account, messageId, maxChars, offset }) => {
      try {
        const c = one(account);
        const gmail = c.gmail;
        const r = await gmail.users.messages.get({ userId: "me", id: messageId, format: "full" });
        return ok({
          id: r.data.id,
          threadId: r.data.threadId,
          link: mailLink(c.account.email, r.data.threadId),
          from: header(r.data, "From"),
          to: header(r.data, "To"),
          cc: header(r.data, "Cc"),
          date: header(r.data, "Date"),
          subject: header(r.data, "Subject"),
          messageIdHeader: header(r.data, "Message-ID"),
          labels: r.data.labelIds,
          attachments: attachments(r.data.payload),
          body: bodyText(r.data.payload, maxChars, offset),
        });
      } catch (e) {
        return fail(e);
      }
    },
  );

  // ---------- labels ----------

  server.registerTool(
    "create_label",
    {
      description: "Create a label in one account. Use '/' for nested labels.",
      inputSchema: { account: z.string(), name: z.string() },
      annotations: { destructiveHint: false },
    },
    async ({ account, name }) => {
      try {
        const r = await one(account).gmail.users.labels.create({ userId: "me", requestBody: { name } });
        return ok({ id: r.data.id, name: r.data.name });
      } catch (e) {
        return fail(e);
      }
    },
  );

  server.registerTool(
    "update_label",
    {
      description: "Rename a label in one account.",
      inputSchema: { account: z.string(), labelId: z.string(), name: z.string() },
      annotations: { destructiveHint: false },
    },
    async ({ account, labelId, name }) => {
      try {
        const r = await one(account).gmail.users.labels.patch({ userId: "me", id: labelId, requestBody: { name } });
        return ok({ id: r.data.id, name: r.data.name });
      } catch (e) {
        return fail(e);
      }
    },
  );

  server.registerTool(
    "delete_label",
    {
      description: "Delete a label from one account. Messages keep existing; they just lose the label.",
      inputSchema: { account: z.string(), labelId: z.string() },
      annotations: { destructiveHint: true },
    },
    async ({ account, labelId }) => {
      try {
        await one(account).gmail.users.labels.delete({ userId: "me", id: labelId });
        return ok({ deleted: true });
      } catch (e) {
        return fail(e);
      }
    },
  );

  // ---------- drafts ----------

  server.registerTool(
    "list_drafts",
    {
      description: "List drafts in one account.",
      inputSchema: { account: z.string(), maxResults: z.number().int().min(1).max(100).default(20) },
      annotations: { readOnlyHint: true },
    },
    async ({ account, maxResults }) => {
      try {
        const { gmail } = one(account);
        const r = await gmail.users.drafts.list({ userId: "me", maxResults });
        const drafts = await mapLimit(r.data.drafts ?? [], 8, async (d) => {
          const g = await gmail.users.drafts.get({ userId: "me", id: d.id!, format: "metadata" });
          return {
            draftId: d.id,
            threadId: g.data.message?.threadId,
            to: header(g.data.message ?? {}, "To"),
            subject: header(g.data.message ?? {}, "Subject"),
            snippet: g.data.message?.snippet,
          };
        });
        return ok(drafts);
      } catch (e) {
        return fail(e);
      }
    },
  );

  server.registerTool(
    "get_draft",
    {
      description: "Read one draft in full.",
      inputSchema: { account: z.string(), draftId: z.string() },
      annotations: { readOnlyHint: true },
    },
    async ({ account, draftId }) => {
      try {
        const r = await one(account).gmail.users.drafts.get({ userId: "me", id: draftId, format: "full" });
        const m = r.data.message ?? {};
        return ok({
          draftId: r.data.id,
          to: header(m, "To"),
          cc: header(m, "Cc"),
          subject: header(m, "Subject"),
          body: bodyText(m.payload),
        });
      } catch (e) {
        return fail(e);
      }
    },
  );

  server.registerTool(
    "update_draft",
    {
      description: "Replace the contents of an existing draft (does not send).",
      inputSchema: {
        account: z.string(),
        draftId: z.string(),
        to: z.string(),
        cc: z.string().optional(),
        subject: z.string(),
        body: z.string(),
      },
      annotations: { destructiveHint: false },
    },
    async (a) => {
      try {
        const c = one(a.account);
        const raw = buildRaw({ from: c.account.email, to: a.to, cc: a.cc, subject: a.subject, body: a.body });
        const r = await c.gmail.users.drafts.update({
          userId: "me",
          id: a.draftId,
          requestBody: { message: { raw } },
        });
        return ok({ draftId: r.data.id });
      } catch (e) {
        return fail(e);
      }
    },
  );

  server.registerTool(
    "delete_draft",
    {
      description: "Delete a draft from one account.",
      inputSchema: { account: z.string(), draftId: z.string() },
      annotations: { destructiveHint: true },
    },
    async ({ account, draftId }) => {
      try {
        await one(account).gmail.users.drafts.delete({ userId: "me", id: draftId });
        return ok({ deleted: true });
      } catch (e) {
        return fail(e);
      }
    },
  );

  // ---------- message/thread actions ----------

  server.registerTool(
    "untrash_messages",
    {
      description: "Restore messages from Trash in one account.",
      inputSchema: { account: z.string(), messageIds: z.array(z.string()).min(1).max(50) },
      annotations: { destructiveHint: false },
    },
    async ({ account, messageIds }) => {
      try {
        const { gmail } = one(account);
        for (const id of messageIds) await gmail.users.messages.untrash({ userId: "me", id });
        return ok({ restored: messageIds.length });
      } catch (e) {
        return fail(e);
      }
    },
  );

  server.registerTool(
    "trash_threads",
    {
      description: "Move whole threads to Trash in one account (recoverable for 30 days).",
      inputSchema: { account: z.string(), threadIds: z.array(z.string()).min(1).max(50) },
      annotations: { destructiveHint: true },
    },
    async ({ account, threadIds }) => {
      try {
        const { gmail } = one(account);
        for (const id of threadIds) await gmail.users.threads.trash({ userId: "me", id });
        return ok({ trashed: threadIds.length });
      } catch (e) {
        return fail(e);
      }
    },
  );

  server.registerTool(
    "modify_threads",
    {
      description:
        "Add/remove labels on whole threads in one account (e.g. archive = remove INBOX, mark read = remove UNREAD, spam = add SPAM).",
      inputSchema: {
        account: z.string(),
        threadIds: z.array(z.string()).min(1).max(50),
        addLabelIds: z.array(z.string()).optional(),
        removeLabelIds: z.array(z.string()).optional(),
      },
      annotations: { destructiveHint: false },
    },
    async ({ account, threadIds, addLabelIds, removeLabelIds }) => {
      try {
        const { gmail } = one(account);
        for (const id of threadIds) {
          await gmail.users.threads.modify({ userId: "me", id, requestBody: { addLabelIds, removeLabelIds } });
        }
        return ok({ modified: threadIds.length });
      } catch (e) {
        return fail(e);
      }
    },
  );

  server.registerTool(
    "forward_message",
    {
      description:
        "Forward a message (text body, no attachments) from one account to a recipient. SENDS immediately: confirm recipient with the user first.",
      inputSchema: { account: z.string(), messageId: z.string(), to: z.string(), note: z.string().optional() },
      annotations: { destructiveHint: true, openWorldHint: true },
    },
    async ({ account, messageId, to, note }) => {
      try {
        const c = one(account);
        const r = await c.gmail.users.messages.get({ userId: "me", id: messageId, format: "full" });
        const body =
          `${note ? note + "\n\n" : ""}---------- Forwarded message ---------\n` +
          `From: ${header(r.data, "From")}\nDate: ${header(r.data, "Date")}\n` +
          `Subject: ${header(r.data, "Subject")}\nTo: ${header(r.data, "To")}\n\n${bodyText(r.data.payload)}`;
        const raw = buildRaw({
          from: c.account.email,
          to,
          subject: `Fwd: ${header(r.data, "Subject").replace(/[\r\n]/g, " ")}`,
          body,
        });
        const s = await c.gmail.users.messages.send({ userId: "me", requestBody: { raw } });
        return ok({ forwarded: true, id: s.data.id });
      } catch (e) {
        return fail(e);
      }
    },
  );

  server.registerTool(
    "modify_by_query",
    {
      description:
        "Bulk action on every message matching a Gmail query in ONE account: add/remove labels, or move to Trash (recoverable 30 days). dryRun defaults to TRUE and only reports the count and a sample; call again with dryRun=false after the user confirms. No permanent delete.",
      inputSchema: {
        account: z.string(),
        query: z.string().min(3),
        addLabelIds: z.array(z.string()).optional(),
        removeLabelIds: z.array(z.string()).optional(),
        trash: z.boolean().default(false),
        dryRun: z.boolean().default(true),
        maxMessages: z.number().int().min(1).max(5000).default(1000),
      },
      annotations: { destructiveHint: true },
    },
    async ({ account, query, addLabelIds, removeLabelIds, trash, dryRun, maxMessages }) => {
      try {
        const { gmail } = one(account);
        const { ids, truncated } = await collectIds(gmail, query, maxMessages);
        if (dryRun) {
          const sample = await mapLimit(ids.slice(0, 5), 5, async (id) => {
            const r = await gmail.users.messages.get({
              userId: "me",
              id,
              format: "metadata",
              metadataHeaders: ["From", "Subject"],
            });
            return { from: header(r.data, "From"), subject: header(r.data, "Subject") };
          });
          return ok({ dryRun: true, wouldAffect: ids.length, moreMatchesBeyondLimit: truncated, sample });
        }
        const add = [...(addLabelIds ?? []), ...(trash ? ["TRASH"] : [])];
        const remove = [...(removeLabelIds ?? []), ...(trash ? ["INBOX"] : [])];
        if (add.length === 0 && remove.length === 0) throw new Error("Nothing to do: give labels or trash=true");
        for (let i = 0; i < ids.length; i += 1000) {
          await gmail.users.messages.batchModify({
            userId: "me",
            requestBody: { ids: ids.slice(i, i + 1000), addLabelIds: add, removeLabelIds: remove },
          });
        }
        return ok({ dryRun: false, affected: ids.length, moreMatchesBeyondLimit: truncated });
      } catch (e) {
        return fail(e);
      }
    },
  );
}
