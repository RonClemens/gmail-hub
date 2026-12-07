import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { z } from "zod";
import { type Account, type Clients, pick } from "./accounts.js";
import { bodyText, buildRaw, header, mailLink } from "./mail.js";
import { accountsArg, fail, mapLimit, ok, perAccount } from "./common.js";
import { registerMoreTools } from "./tools2.js";

type ClientFactory = (a: Account) => Clients;

export function registerTools(server: McpServer, accounts: Account[], make: ClientFactory) {
  const one = (alias: string) => make(pick(accounts, [alias])[0]);

  server.registerTool(
    "list_accounts",
    {
      description: "List the Google accounts connected to this hub (alias and email).",
      annotations: { readOnlyHint: true },
    },
    async () => ok(accounts.map((a) => ({ alias: a.alias, email: a.email }))),
  );

  server.registerTool(
    "search_mail",
    {
      description:
        "Search mail across all (or selected) Gmail accounts using Gmail search syntax. Returns merged results, newest first, tagged with account. Supports paging: pass each account's nextPageToken back in pageTokens to get the next page. Also returns Gmail's resultSizeEstimate per account; use count_mail for exact counts.",
      inputSchema: {
        query: z.string().describe("Gmail query, e.g. 'is:unread in:inbox newer_than:2d'"),
        accounts: accountsArg,
        maxPerAccount: z.number().int().min(1).max(100).default(15),
        pageTokens: z
          .record(z.string(), z.string())
          .optional()
          .describe("Map of account alias to the nextPageToken from a previous call"),
      },
      annotations: { readOnlyHint: true },
    },
    async ({ query, accounts: sel, maxPerAccount, pageTokens }) => {
      try {
        const { results, errors } = await perAccount(pick(accounts, sel), async (a) => {
          const { gmail } = make(a);
          const list = await gmail.users.messages.list({
            userId: "me",
            q: query,
            maxResults: maxPerAccount,
            pageToken: pageTokens?.[a.alias],
          });
          const msgs = await mapLimit(list.data.messages ?? [], 10, async (m) => {
            const r = await gmail.users.messages.get({
              userId: "me",
              id: m.id!,
              format: "metadata",
              metadataHeaders: ["From", "To", "Subject", "Date"],
            });
            return {
              account: a.alias,
              id: r.data.id,
              threadId: r.data.threadId,
              link: mailLink(a.email, r.data.threadId),
              from: header(r.data, "From"),
              to: header(r.data, "To"),
              subject: header(r.data, "Subject"),
              date: header(r.data, "Date"),
              internalDate: Number(r.data.internalDate ?? 0),
              unread: r.data.labelIds?.includes("UNREAD") ?? false,
              labels: r.data.labelIds,
              snippet: r.data.snippet,
            };
          });
          return {
            msgs,
            page: {
              account: a.alias,
              resultSizeEstimate: list.data.resultSizeEstimate ?? null,
              nextPageToken: list.data.nextPageToken ?? null,
            },
          };
        });
        const merged = results.flatMap((r) => r.msgs).sort((x, y) => y.internalDate - x.internalDate);
        return ok({ count: merged.length, messages: merged, accounts: results.map((r) => r.page), errors });
      } catch (e) {
        return fail(e);
      }
    },
  );

  server.registerTool(
    "digest",
    {
      description:
        "Unified digest: unread inbox mail from all (or selected) accounts in the last N hours, grouped by account. Promotions/social/forums are counted but not listed.",
      inputSchema: {
        sinceHours: z.number().int().min(1).max(336).default(48),
        accounts: accountsArg,
        maxPerAccount: z.number().int().min(1).max(50).default(25),
      },
      annotations: { readOnlyHint: true },
    },
    async ({ sinceHours, accounts: sel, maxPerAccount }) => {
      try {
        const days = Math.max(1, Math.ceil(sinceHours / 24));
        const { results, errors } = await perAccount(pick(accounts, sel), async (a) => {
          const { gmail } = make(a);
          const base = `in:inbox is:unread newer_than:${days}d`;
          const [main, noise] = await Promise.all([
            gmail.users.messages.list({
              userId: "me",
              q: `${base} -category:promotions -category:social -category:forums`,
              maxResults: maxPerAccount,
            }),
            gmail.users.messages.list({
              userId: "me",
              q: `${base} (category:promotions OR category:social OR category:forums)`,
              maxResults: 100,
            }),
          ]);
          const items = await Promise.all(
            (main.data.messages ?? []).map(async (m) => {
              const r = await gmail.users.messages.get({
                userId: "me",
                id: m.id!,
                format: "metadata",
                metadataHeaders: ["From", "Subject", "Date"],
              });
              return {
                id: r.data.id,
                threadId: r.data.threadId,
                link: mailLink(a.email, r.data.threadId),
                from: header(r.data, "From"),
                subject: header(r.data, "Subject"),
                date: header(r.data, "Date"),
                snippet: r.data.snippet,
              };
            }),
          );
          return {
            account: a.alias,
            email: a.email,
            unread: items,
            promoSocialForumCount: noise.data.messages?.length ?? 0,
          };
        });
        return ok({ windowDays: days, accounts: results, errors });
      } catch (e) {
        return fail(e);
      }
    },
  );

  server.registerTool(
    "read_thread",
    {
      description: "Read a full email thread (plain-text bodies, truncated) from one account.",
      inputSchema: {
        account: z.string(),
        threadId: z.string(),
        maxChars: z.number().int().min(1000).max(200000).default(30000).describe("Max characters of body text per message"),
        offset: z.number().int().min(0).default(0).describe("Start reading at this character, to continue a long email"),
      },
      annotations: { readOnlyHint: true },
    },
    async ({ account, threadId, maxChars, offset }) => {
      try {
        const c = one(account);
        const gmail = c.gmail;
        const t = await gmail.users.threads.get({ userId: "me", id: threadId, format: "full" });
        return ok({
          id: t.data.id,
          link: mailLink(c.account.email, t.data.id),
          messages: (t.data.messages ?? []).map((m) => ({
            id: m.id,
            from: header(m, "From"),
            to: header(m, "To"),
            cc: header(m, "Cc"),
            date: header(m, "Date"),
            subject: header(m, "Subject"),
            labels: m.labelIds,
            body: bodyText(m.payload, maxChars, offset),
          })),
        });
      } catch (e) {
        return fail(e);
      }
    },
  );

  server.registerTool(
    "agenda",
    {
      description:
        "Unified agenda: events from all calendars you can see, across all (or selected) accounts, merged chronologically.",
      inputSchema: {
        days: z.number().int().min(1).max(60).default(7),
        startOffsetDays: z.number().int().min(0).max(365).default(0),
        accounts: accountsArg,
      },
      annotations: { readOnlyHint: true },
    },
    async ({ days, startOffsetDays, accounts: sel }) => {
      try {
        const start = new Date();
        start.setHours(0, 0, 0, 0);
        start.setDate(start.getDate() + startOffsetDays);
        const end = new Date(start);
        end.setDate(end.getDate() + days);
        const { results, errors } = await perAccount(pick(accounts, sel), async (a) => {
          const { calendar } = make(a);
          const cals = await calendar.calendarList.list({ minAccessRole: "reader" });
          const lists = await Promise.all(
            (cals.data.items ?? [])
              .filter((c) => c.selected !== false)
              .map(async (c) => {
                const ev = await calendar.events.list({
                  calendarId: c.id!,
                  timeMin: start.toISOString(),
                  timeMax: end.toISOString(),
                  singleEvents: true,
                  orderBy: "startTime",
                  maxResults: 100,
                });
                return (ev.data.items ?? []).map((e) => ({
                  account: a.alias,
                  calendar: c.summary,
                  calendarId: c.id,
                  eventId: e.id,
                  title: e.summary,
                  start: e.start?.dateTime ?? e.start?.date,
                  end: e.end?.dateTime ?? e.end?.date,
                  allDay: !e.start?.dateTime,
                  location: e.location,
                  status: e.status,
                  link: e.htmlLink,
                }));
              }),
          );
          return lists.flat();
        });
        // Same invite on several of your accounts shows up once per account; dedupe by iCalUID-ish key.
        const seen = new Set<string>();
        const merged = results
          .flat()
          .sort((x, y) => String(x.start).localeCompare(String(y.start)))
          .filter((e) => {
            const k = `${e.title}|${e.start}|${e.end}`;
            if (seen.has(k)) return false;
            seen.add(k);
            return true;
          });
        return ok({ from: start.toISOString(), to: end.toISOString(), events: merged, errors });
      } catch (e) {
        return fail(e);
      }
    },
  );

  // ---------- write actions (full access) ----------

  server.registerTool(
    "send_mail",
    {
      description:
        "SEND an email from a chosen account. Pass threadId, inReplyTo and references to reply in-thread. Confirm recipient and content with the user first.",
      inputSchema: {
        account: z.string(),
        to: z.string(),
        cc: z.string().optional(),
        subject: z.string(),
        body: z.string(),
        threadId: z.string().optional(),
        inReplyTo: z.string().optional().describe("Message-ID header of the message being replied to"),
        references: z.string().optional(),
      },
      annotations: { destructiveHint: true, openWorldHint: true },
    },
    async (args) => {
      try {
        const c = one(args.account);
        const raw = buildRaw({
          from: c.account.email,
          to: args.to,
          cc: args.cc,
          subject: args.subject,
          body: args.body,
          inReplyTo: args.inReplyTo,
          references: args.references,
        });
        const r = await c.gmail.users.messages.send({
          userId: "me",
          requestBody: { raw, threadId: args.threadId },
        });
        return ok({ sent: true, id: r.data.id, threadId: r.data.threadId });
      } catch (e) {
        return fail(e);
      }
    },
  );

  server.registerTool(
    "create_draft",
    {
      description: "Create a draft email in a chosen account (does not send).",
      inputSchema: {
        account: z.string(),
        to: z.string(),
        cc: z.string().optional(),
        subject: z.string(),
        body: z.string(),
        threadId: z.string().optional(),
      },
      annotations: { readOnlyHint: false, destructiveHint: false },
    },
    async (args) => {
      try {
        const c = one(args.account);
        const raw = buildRaw({
          from: c.account.email,
          to: args.to,
          cc: args.cc,
          subject: args.subject,
          body: args.body,
        });
        const r = await c.gmail.users.drafts.create({
          userId: "me",
          requestBody: { message: { raw, threadId: args.threadId } },
        });
        return ok({ draftId: r.data.id });
      } catch (e) {
        return fail(e);
      }
    },
  );

  server.registerTool(
    "modify_messages",
    {
      description:
        "Add/remove labels on messages in one account. Mark read = remove UNREAD. Archive = remove INBOX. Star = add STARRED. Use list_labels for custom label ids.",
      inputSchema: {
        account: z.string(),
        messageIds: z.array(z.string()).min(1).max(100),
        addLabelIds: z.array(z.string()).optional(),
        removeLabelIds: z.array(z.string()).optional(),
      },
      annotations: { destructiveHint: false },
    },
    async ({ account, messageIds, addLabelIds, removeLabelIds }) => {
      try {
        const { gmail } = one(account);
        await gmail.users.messages.batchModify({
          userId: "me",
          requestBody: { ids: messageIds, addLabelIds, removeLabelIds },
        });
        return ok({ modified: messageIds.length });
      } catch (e) {
        return fail(e);
      }
    },
  );

  server.registerTool(
    "list_labels",
    {
      description: "List labels (id and name) for one account.",
      inputSchema: { account: z.string() },
      annotations: { readOnlyHint: true },
    },
    async ({ account }) => {
      try {
        const { gmail } = one(account);
        const r = await gmail.users.labels.list({ userId: "me" });
        return ok((r.data.labels ?? []).map((l) => ({ id: l.id, name: l.name, type: l.type })));
      } catch (e) {
        return fail(e);
      }
    },
  );

  server.registerTool(
    "trash_messages",
    {
      description:
        "Move messages to Trash in one account (recoverable for 30 days). This hub has no permanent-delete tool.",
      inputSchema: { account: z.string(), messageIds: z.array(z.string()).min(1).max(50) },
      annotations: { destructiveHint: true },
    },
    async ({ account, messageIds }) => {
      try {
        const { gmail } = one(account);
        for (const id of messageIds) await gmail.users.messages.trash({ userId: "me", id });
        return ok({ trashed: messageIds.length });
      } catch (e) {
        return fail(e);
      }
    },
  );

  server.registerTool(
    "create_event",
    {
      description:
        "Create a calendar event on the primary calendar of a chosen account. Use RFC3339 times with offset, or YYYY-MM-DD for all-day.",
      inputSchema: {
        account: z.string(),
        title: z.string(),
        start: z.string(),
        end: z.string(),
        timeZone: z.string().default("America/New_York"),
        location: z.string().optional(),
        description: z.string().optional(),
        attendees: z.array(z.string()).optional().describe("Attendee emails; Google sends invites"),
      },
      annotations: { destructiveHint: false, openWorldHint: true },
    },
    async (a) => {
      try {
        const { calendar } = one(a.account);
        const allDay = /^\d{4}-\d{2}-\d{2}$/.test(a.start);
        const r = await calendar.events.insert({
          calendarId: "primary",
          sendUpdates: a.attendees?.length ? "all" : "none",
          requestBody: {
            summary: a.title,
            location: a.location,
            description: a.description,
            start: allDay ? { date: a.start } : { dateTime: a.start, timeZone: a.timeZone },
            end: allDay ? { date: a.end } : { dateTime: a.end, timeZone: a.timeZone },
            attendees: a.attendees?.map((email) => ({ email })),
          },
        });
        return ok({ eventId: r.data.id, link: r.data.htmlLink });
      } catch (e) {
        return fail(e);
      }
    },
  );

  server.registerTool(
    "delete_event",
    {
      description: "Delete a calendar event from a chosen account's calendar.",
      inputSchema: {
        account: z.string(),
        eventId: z.string(),
        calendarId: z.string().default("primary"),
      },
      annotations: { destructiveHint: true },
    },
    async ({ account, eventId, calendarId }) => {
      try {
        const { calendar } = one(account);
        await calendar.events.delete({ calendarId, eventId, sendUpdates: "none" });
        return ok({ deleted: true });
      } catch (e) {
        return fail(e);
      }
    },
  );

  registerMoreTools(server, accounts, make);
}
