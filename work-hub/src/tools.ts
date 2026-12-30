import type { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { z } from "zod";
import type { AdoClient } from "./ado.js";
import type { OutlookProvider } from "./outlook/types.js";
import { clip, fail, ok, settle } from "./util.js";

export type WorkDeps = {
  outlook?: OutlookProvider;
  ado?: AdoClient;
  outlookWrites?: boolean;
  outlookSend?: boolean;
  adoWrites?: boolean;
};

const addresses = z.array(z.string().min(3)).describe("Email addresses");
const ro = { readOnlyHint: true } as const;

/**
 * Tool names and result shapes follow gmail-hub (digest, search_mail, get_message, agenda, get_event,
 * create_draft, send_mail, create_event) so the same digest and agenda habits work on the work network.
 * Write tools are only registered when turned on, so a read-only setup can't change anything.
 */
export function registerWorkTools(server: McpServer, d: WorkDeps) {
  const { outlook, ado } = d;

  server.registerTool(
    "list_accounts",
    { description: "Show which work connections are on (Outlook backend and Azure DevOps) and the signed-in identities.", annotations: ro },
    async () => {
      const { results, errors } = await settle<Record<string, unknown>>([
        ...(outlook ? [{ name: "outlook", run: async () => ({ outlook: { backend: outlook.kind, writes: !!d.outlookWrites, send: !!d.outlookSend, ...(await outlook.whoami()) } }) }] : []),
        ...(ado ? [{ name: "azure devops", run: async () => ({ azureDevOps: { writes: !!d.adoWrites, user: (await ado.me()).name } }) }] : []),
      ]);
      return ok({ ...Object.assign({}, ...results), errors });
    },
  );

  server.registerTool(
    "digest",
    {
      description:
        "Work digest: unread inbox mail from the last N hours, plus (when Azure DevOps is on) your work items that changed in that window and active pull requests waiting on your review. One failing source never hides the others.",
      inputSchema: {
        sinceHours: z.number().int().min(1).max(336).default(24),
        maxMail: z.number().int().min(1).max(100).default(25),
      },
      annotations: ro,
    },
    async ({ sinceHours, maxMail }) => {
      const out: Record<string, unknown> = { windowHours: sinceHours };
      const { errors } = await settle<void>([
        ...(outlook ? [{ name: "outlook mail", run: async () => void (out.mail = await outlook.unread(sinceHours, maxMail)) }] : []),
        ...(ado
          ? [
              { name: "work items", run: async () => void (out.workItems = await ado.changedSince(Math.ceil(sinceHours / 24), 50)) },
              {
                name: "pull requests",
                run: async () => {
                  const r = await ado.pullRequests("reviewer");
                  out.pullRequestsToReview = r.pullRequests.filter((p) => p.myVote === "no vote" || p.myVote === "waiting for author");
                  if (r.errors.length) out.pullRequestErrors = r.errors;
                },
              },
            ]
          : []),
      ]);
      return ok({ ...out, errors });
    },
  );

  if (outlook) {
    server.registerTool(
      "search_mail",
      {
        description:
          outlook.kind === "graph"
            ? "Search your Outlook mail (Microsoft Graph search, KQL), e.g. 'from:alex subject:review' or plain words. Newest first."
            : outlook.kind === "ews"
              ? "Search Inbox and Sent Items (Exchange Advanced Query Syntax), e.g. 'from:alex subject:review' or plain words."
              : "Search Inbox and Sent Items in Outlook for words in the subject, sender name or body.",
        inputSchema: { query: z.string().min(1), max: z.number().int().min(1).max(100).default(20) },
        annotations: ro,
      },
      async ({ query, max }) => {
        try {
          const messages = await outlook.search(query, max);
          return ok({ count: messages.length, messages });
        } catch (e) {
          return fail(e);
        }
      },
    );

    server.registerTool(
      "get_message",
      {
        description: "Read one Outlook message in full (plain text body), by the id from digest or search_mail.",
        inputSchema: {
          id: z.string().min(1),
          maxChars: z.number().int().min(500).max(200000).default(30000),
          offset: z.number().int().min(0).default(0),
        },
        annotations: ro,
      },
      async ({ id, maxChars, offset }) => {
        try {
          const m = await outlook.getMessage(id);
          return ok({ ...m, body: clip(m.body, maxChars, offset) });
        } catch (e) {
          return fail(e);
        }
      },
    );

    server.registerTool(
      "agenda",
      {
        description: "Outlook calendar events, merged in time order, for N days from today (or from a later start).",
        inputSchema: {
          days: z.number().int().min(1).max(60).default(7),
          startOffsetDays: z.number().int().min(0).max(365).default(0),
        },
        annotations: ro,
      },
      async ({ days, startOffsetDays }) => {
        try {
          const start = new Date();
          start.setHours(0, 0, 0, 0);
          start.setDate(start.getDate() + startOffsetDays);
          const end = new Date(start);
          end.setDate(end.getDate() + days);
          const r = await outlook.agenda(start, end);
          return ok({ from: start.toISOString(), to: end.toISOString(), events: r.events, errors: r.errors });
        } catch (e) {
          return fail(e);
        }
      },
    );

    server.registerTool(
      "get_event",
      {
        description: "One Outlook calendar event in full: description, attendees, organizer, whether it repeats.",
        inputSchema: { eventId: z.string().min(1) },
        annotations: ro,
      },
      async ({ eventId }) => {
        try {
          return ok(await outlook.getEvent(eventId));
        } catch (e) {
          return fail(e);
        }
      },
    );

    if (d.outlookWrites) {
      server.registerTool(
        "create_draft",
        {
          description: "Save an Outlook draft without sending it. Pass replyToId to draft a reply to that message.",
          inputSchema: {
            to: addresses.default([]),
            cc: addresses.optional(),
            subject: z.string().default(""),
            body: z.string(),
            replyToId: z.string().optional(),
          },
        },
        async (a) => {
          try {
            if (!a.replyToId && !a.to.length) throw new Error("A new draft needs at least one 'to' address.");
            return ok({ saved: true, ...(await outlook.createDraft(a)) });
          } catch (e) {
            return fail(e);
          }
        },
      );

      server.registerTool(
        "create_event",
        {
          description:
            "Add a personal block to your Outlook calendar. Nobody is invited. start/end: YYYY-MM-DD for all day, or a date-time (with offset, or read as your work-hub time zone).",
          inputSchema: {
            title: z.string().min(1),
            start: z.string().min(10),
            end: z.string().min(10),
            description: z.string().optional(),
            location: z.string().optional(),
            calendarId: z.string().optional(),
          },
        },
        async (a) => {
          try {
            return ok({ created: true, ...(await outlook.createEvent(a)) });
          } catch (e) {
            return fail(e);
          }
        },
      );
    }

    if (d.outlookWrites && d.outlookSend) {
      server.registerTool(
        "send_mail",
        {
          description: "Send mail from Outlook: either an existing draft (draftId) or a new message. This cannot be undone.",
          inputSchema: {
            draftId: z.string().optional(),
            to: addresses.optional(),
            cc: addresses.optional(),
            subject: z.string().optional(),
            body: z.string().optional(),
          },
          annotations: { destructiveHint: true },
        },
        async (a) => {
          try {
            if (a.draftId) return ok(await outlook.send({ draftId: a.draftId }));
            if (!a.to?.length || a.body === undefined) throw new Error("Pass draftId, or to and body for a new message.");
            return ok(await outlook.send({ to: a.to, cc: a.cc, subject: a.subject ?? "", body: a.body }));
          } catch (e) {
            return fail(e);
          }
        },
      );
    }
  }

  if (ado) {
    server.registerTool(
      "ado_my_work",
      { description: "Open Azure DevOps work items assigned to you, most recently changed first.", inputSchema: { top: z.number().int().min(1).max(200).default(50) }, annotations: ro },
      async ({ top }) => {
        try {
          const items = await ado.myWork(top);
          return ok({ count: items.length, workItems: items });
        } catch (e) {
          return fail(e);
        }
      },
    );

    server.registerTool(
      "ado_query",
      {
        description:
          "Run a WIQL query, e.g. \"SELECT [System.Id] FROM WorkItems WHERE [System.TeamProject] = @project AND [System.State] = 'Active'\". Pass project when the query uses @project.",
        inputSchema: { wiql: z.string().min(10), project: z.string().optional(), top: z.number().int().min(1).max(200).default(50) },
        annotations: ro,
      },
      async ({ wiql, project, top }) => {
        try {
          const items = await ado.wiql(wiql, top, project);
          return ok({ count: items.length, workItems: items });
        } catch (e) {
          return fail(e);
        }
      },
    );

    server.registerTool(
      "ado_get_work_item",
      {
        description: "One work item in full: description, acceptance criteria, tags, links and comments.",
        inputSchema: { id: z.number().int().min(1), comments: z.boolean().default(true) },
        annotations: ro,
      },
      async ({ id, comments }) => {
        try {
          return ok(await ado.getWorkItem(id, comments));
        } catch (e) {
          return fail(e);
        }
      },
    );

    server.registerTool(
      "ado_pull_requests",
      {
        description: "Pull requests where you are a reviewer (default) or the author, with each reviewer's vote.",
        inputSchema: {
          role: z.enum(["reviewer", "author"]).default("reviewer"),
          status: z.enum(["active", "completed", "abandoned", "all"]).default("active"),
        },
        annotations: ro,
      },
      async ({ role, status }) => {
        try {
          return ok(await ado.pullRequests(role, status));
        } catch (e) {
          return fail(e);
        }
      },
    );

    server.registerTool(
      "ado_get_pull_request",
      {
        description: "One pull request in full, by project, repository name and id.",
        inputSchema: { project: z.string().min(1), repository: z.string().min(1), id: z.number().int().min(1) },
        annotations: ro,
      },
      async ({ project, repository, id }) => {
        try {
          return ok(await ado.getPullRequest(project, repository, id));
        } catch (e) {
          return fail(e);
        }
      },
    );

    if (d.adoWrites) {
      server.registerTool(
        "ado_add_comment",
        { description: "Add a discussion comment to a work item.", inputSchema: { id: z.number().int().min(1), text: z.string().min(1) } },
        async ({ id, text }) => {
          try {
            return ok({ updated: true, workItem: await ado.addComment(id, text) });
          } catch (e) {
            return fail(e);
          }
        },
      );

      server.registerTool(
        "ado_update_work_item",
        {
          description: "Change a work item's state, assignee or other fields (by reference name, e.g. Microsoft.VSTS.Scheduling.RemainingWork).",
          inputSchema: {
            id: z.number().int().min(1),
            state: z.string().optional(),
            assignedTo: z.string().optional(),
            fields: z.record(z.string(), z.union([z.string(), z.number()])).optional(),
          },
        },
        async ({ id, ...changes }) => {
          try {
            return ok({ updated: true, workItem: await ado.updateWorkItem(id, changes) });
          } catch (e) {
            return fail(e);
          }
        },
      );
    }
  }
}
