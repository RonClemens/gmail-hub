import { type Fetch, HttpError, hasOffset, isDate, nextDay, noLineBreaks, request, zonedFromInstant, zonedFromLocal } from "../util.js";
import {
  type DraftInput,
  type EventFull,
  type EventSummary,
  type MailFull,
  type MailSummary,
  type NewEvent,
  type OutlookProvider,
  dedupeEvents,
  person,
} from "./types.js";

const MSG_FIELDS = "id,conversationId,subject,from,receivedDateTime,bodyPreview,isRead,webLink";
const EVT_FIELDS = "id,subject,start,end,isAllDay,location,organizer,showAs,webLink,iCalUId,isCancelled";
const q = encodeURIComponent;

/** Outlook mail and calendar through Microsoft Graph (Microsoft 365, including GCC, GCC High and DoD). */
export class GraphOutlook implements OutlookProvider {
  readonly kind = "graph" as const;
  private readonly f: Fetch;
  constructor(
    private readonly o: { graphBase: string; token: () => Promise<string>; tz: string; fetch?: Fetch },
  ) {
    this.f = o.fetch ?? fetch;
  }

  private async call(path: string, init: { method?: string; body?: unknown } = {}): Promise<any> {
    const url = path.startsWith("https://") ? path : `${this.o.graphBase}/v1.0${path}`;
    const r = await request(this.f, url, {
      method: init.method ?? "GET",
      headers: {
        Authorization: `Bearer ${await this.o.token()}`,
        Accept: "application/json",
        Prefer: `outlook.timezone="${this.o.tz}", outlook.body-content-type="text"`,
        ...(init.body !== undefined ? { "Content-Type": "application/json" } : {}),
      },
      body: init.body !== undefined ? JSON.stringify(init.body) : undefined,
    });
    if (r.status === 202 || r.status === 204) return null;
    const j: any = await r.json().catch(() => ({}));
    if (!r.ok) throw new HttpError(`Graph ${r.status}: ${j?.error?.message ?? j?.error?.code ?? "request failed"}`, r.status);
    return j;
  }

  /** Follow @odata.nextLink until max items. */
  private async list(path: string, max: number): Promise<any[]> {
    const out: any[] = [];
    let next: string | undefined = path;
    while (next && out.length < max) {
      const j: any = await this.call(next);
      out.push(...(j.value ?? []));
      next = j["@odata.nextLink"];
    }
    return out.slice(0, max);
  }

  private mail(m: any): MailSummary {
    return {
      id: m.id,
      conversationId: m.conversationId,
      from: person(m.from?.emailAddress?.name, m.from?.emailAddress?.address),
      subject: m.subject ?? "",
      received: m.receivedDateTime ? zonedFromInstant(m.receivedDateTime, this.o.tz) : "",
      preview: m.bodyPreview,
      unread: m.isRead === false,
      link: m.webLink,
    };
  }

  private when(t: any, allDay: boolean): string {
    const v = String(t?.dateTime ?? "");
    if (allDay) return v.slice(0, 10);
    return hasOffset(v) ? zonedFromInstant(v, this.o.tz) : zonedFromLocal(v, this.o.tz);
  }

  private event(e: any, cal?: { id: string; name?: string }): EventSummary {
    return {
      eventId: e.id,
      calendar: cal?.name,
      calendarId: cal?.id,
      title: e.subject ?? "",
      start: this.when(e.start, !!e.isAllDay),
      end: this.when(e.end, !!e.isAllDay),
      allDay: !!e.isAllDay,
      location: e.location?.displayName || undefined,
      organizer: person(e.organizer?.emailAddress?.name, e.organizer?.emailAddress?.address) || undefined,
      showAs: e.showAs,
      link: e.webLink,
      uid: e.iCalUId,
    };
  }

  async whoami() {
    const j = await this.call("/me?$select=displayName,mail,userPrincipalName");
    return { mailbox: j.mail ?? j.userPrincipalName, name: j.displayName };
  }

  async unread(sinceHours: number, max: number) {
    const since = new Date(Date.now() - sinceHours * 3600_000).toISOString();
    // Graph wants $orderby properties to appear first in $filter.
    const filter = `receivedDateTime ge ${since} and isRead eq false`;
    const rows = await this.list(
      `/me/mailFolders/inbox/messages?$filter=${q(filter)}&$orderby=receivedDateTime%20desc&$top=${Math.min(max, 50)}&$select=${MSG_FIELDS}`,
      max,
    );
    return rows.map((m) => this.mail(m));
  }

  async search(query: string, max: number) {
    const kql = `"${query.replace(/\\/g, "\\\\").replace(/"/g, '\\"')}"`;
    const rows = await this.list(`/me/messages?$search=${q(kql)}&$top=${Math.min(max, 50)}&$select=${MSG_FIELDS}`, max);
    return rows.map((m) => this.mail(m));
  }

  async getMessage(id: string): Promise<MailFull> {
    const m = await this.call(`/me/messages/${q(id)}?$select=${MSG_FIELDS},body,toRecipients,ccRecipients`);
    const list = (xs: any[] = []) => xs.map((r) => person(r.emailAddress?.name, r.emailAddress?.address)).join(", ");
    return { ...this.mail(m), to: list(m.toRecipients), cc: list(m.ccRecipients), body: m.body?.content ?? "" };
  }

  async agenda(start: Date, end: Date) {
    const cals: any[] = await this.list("/me/calendars?$select=id,name&$top=50", 100);
    const errors: string[] = [];
    const lists = await Promise.all(
      cals.map(async (c) => {
        try {
          const rows = await this.list(
            `/me/calendars/${q(c.id)}/calendarView?startDateTime=${q(start.toISOString())}&endDateTime=${q(end.toISOString())}&$top=100&$select=${EVT_FIELDS}`,
            500,
          );
          return rows.filter((e) => !e.isCancelled).map((e) => this.event(e, c));
        } catch (e) {
          errors.push(`${c.name ?? c.id}: ${e instanceof Error ? e.message : e}`);
          return [];
        }
      }),
    );
    return { events: dedupeEvents(lists.flat()), errors };
  }

  async getEvent(id: string): Promise<EventFull> {
    const e = await this.call(`/me/events/${q(id)}?$select=${EVT_FIELDS},body,attendees,recurrence,type`);
    return {
      ...this.event(e),
      description: e.body?.content || undefined,
      attendees: (e.attendees ?? []).map((a: any) => person(a.emailAddress?.name, a.emailAddress?.address)),
      recurring: Boolean(e.recurrence) || e.type === "occurrence",
    };
  }

  private recipients(xs?: string[]) {
    return (xs ?? []).map((address) => ({ emailAddress: { address } }));
  }

  async createDraft(d: DraftInput) {
    noLineBreaks(d.subject, ...d.to, ...(d.cc ?? []));
    if (d.replyToId) {
      const r = await this.call(`/me/messages/${q(d.replyToId)}/createReply`, { method: "POST", body: { comment: d.body } });
      if (d.to.length || d.cc?.length) {
        await this.call(`/me/messages/${q(r.id)}`, {
          method: "PATCH",
          body: { ...(d.to.length ? { toRecipients: this.recipients(d.to) } : {}), ...(d.cc?.length ? { ccRecipients: this.recipients(d.cc) } : {}) },
        });
      }
      return { id: r.id, link: r.webLink };
    }
    const r = await this.call("/me/messages", {
      method: "POST",
      body: {
        subject: d.subject,
        body: { contentType: "Text", content: d.body },
        toRecipients: this.recipients(d.to),
        ccRecipients: this.recipients(d.cc),
      },
    });
    return { id: r.id, link: r.webLink };
  }

  async send(d: { draftId: string } | DraftInput) {
    if ("draftId" in d) {
      await this.call(`/me/messages/${q(d.draftId)}/send`, { method: "POST" });
    } else {
      noLineBreaks(d.subject, ...d.to, ...(d.cc ?? []));
      await this.call("/me/sendMail", {
        method: "POST",
        body: {
          message: {
            subject: d.subject,
            body: { contentType: "Text", content: d.body },
            toRecipients: this.recipients(d.to),
            ccRecipients: this.recipients(d.cc),
          },
          saveToSentItems: true,
        },
      });
    }
    return { sent: true as const };
  }

  private at(v: string) {
    if (isDate(v)) return { dateTime: `${v}T00:00:00`, timeZone: this.o.tz };
    if (hasOffset(v)) return { dateTime: new Date(v).toISOString().replace(/\.\d+Z$/, ""), timeZone: "UTC" };
    return { dateTime: v, timeZone: this.o.tz };
  }

  async createEvent(e: NewEvent) {
    const allDay = isDate(e.start);
    const end = allDay && e.end === e.start ? nextDay(e.start) : e.end;
    // No attendees: this only adds your own calendar block, so nobody gets an invite.
    const r = await this.call(e.calendarId ? `/me/calendars/${q(e.calendarId)}/events` : "/me/events", {
      method: "POST",
      body: {
        subject: e.title,
        body: e.description ? { contentType: "Text", content: e.description } : undefined,
        start: this.at(e.start),
        end: this.at(end),
        isAllDay: allDay,
        location: e.location ? { displayName: e.location } : undefined,
      },
    });
    return { id: r.id, link: r.webLink };
  }
}
