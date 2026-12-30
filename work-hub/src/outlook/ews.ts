import { XMLParser } from "fast-xml-parser";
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

export const xml = (s: string) =>
  s.replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&apos;" })[c]!);
const arr = <T>(x: T | T[] | undefined): T[] => (x === undefined || x === null ? [] : Array.isArray(x) ? x : [x]);
const txt = (x: any): string => (x === undefined || x === null ? "" : typeof x === "object" ? String(x["#text"] ?? "") : String(x));
const field = (uri: string) => `<t:FieldURI FieldURI="${uri}"/>`;

const parser = new XMLParser({ ignoreAttributes: false, attributeNamePrefix: "@_", removeNSPrefix: true, parseTagValue: false });

/** On-premises Exchange (or Exchange Online) through Exchange Web Services. Basic or bearer auth over https. */
export class EwsOutlook implements OutlookProvider {
  readonly kind = "ews" as const;
  private readonly f: Fetch;
  constructor(
    private readonly o: {
      url: string;
      authHeader: () => Promise<string>;
      version: string; // e.g. Exchange2013_SP1, Exchange2016
      tz: string;
      mailbox?: string;
      fetch?: Fetch;
    },
  ) {
    this.f = o.fetch ?? fetch;
  }

  private get hasPreview() {
    return !/^Exchange20(07|10)/.test(this.o.version);
  }

  async soap(body: string): Promise<any> {
    const env =
      `<?xml version="1.0" encoding="utf-8"?>` +
      `<soap:Envelope xmlns:soap="http://schemas.xmlsoap.org/soap/envelope/" xmlns:t="http://schemas.microsoft.com/exchange/services/2006/types" xmlns:m="http://schemas.microsoft.com/exchange/services/2006/messages">` +
      `<soap:Header><t:RequestServerVersion Version="${xml(this.o.version)}"/></soap:Header>` +
      `<soap:Body>${body}</soap:Body></soap:Envelope>`;
    const r = await request(this.f, this.o.url, {
      method: "POST",
      headers: { "Content-Type": "text/xml; charset=utf-8", Accept: "text/xml", Authorization: await this.o.authHeader() },
      body: env,
    });
    const text = await r.text();
    if (r.status === 401) throw new HttpError("EWS 401: the server refused the sign-in. Check EWS_AUTH and the credentials, or use OUTLOOK_PROVIDER=com if your Exchange only allows Windows sign-in (NTLM/Kerberos).", 401);
    let doc: any;
    try {
      doc = parser.parse(text);
    } catch {
      throw new HttpError(`EWS ${r.status}: response was not XML`, r.status);
    }
    const b = doc?.Envelope?.Body;
    if (b?.Fault) throw new HttpError(`EWS fault: ${txt(b.Fault.faultstring) || txt(b.Fault.Reason?.Text) || "unknown"}`, r.status);
    if (!r.ok || !b) throw new HttpError(`EWS ${r.status}: request failed`, r.status);
    return b;
  }

  /** The single ResponseMessage inside an operation's response, with errors raised. */
  private one(body: any, op: string): any {
    const msgs = body?.[`${op}Response`]?.ResponseMessages ?? {};
    const m = arr(msgs[`${op}ResponseMessage`])[0];
    if (!m) throw new Error(`EWS ${op}: empty response`);
    if (m["@_ResponseClass"] === "Error") throw new Error(`EWS ${op}: ${txt(m.MessageText) || txt(m.ResponseCode)}`);
    return m;
  }

  private mail(m: any): MailSummary {
    return {
      id: m.ItemId?.["@_Id"],
      conversationId: m.ConversationId?.["@_Id"],
      from: person(txt(m.From?.Mailbox?.Name), txt(m.From?.Mailbox?.EmailAddress)),
      subject: txt(m.Subject),
      received: m.DateTimeReceived ? zonedFromInstant(txt(m.DateTimeReceived), this.o.tz) : "",
      preview: m.Preview !== undefined ? txt(m.Preview) : undefined,
      unread: m.IsRead !== undefined ? txt(m.IsRead) === "false" : undefined,
    };
  }

  private msgShape() {
    const extra = ["item:Subject", "message:From", "item:DateTimeReceived", "message:IsRead", "item:ConversationId"];
    if (this.hasPreview) extra.push("item:Preview");
    return `<m:ItemShape><t:BaseShape>IdOnly</t:BaseShape><t:AdditionalProperties>${extra.map(field).join("")}</t:AdditionalProperties></m:ItemShape>`;
  }

  async whoami() {
    return { mailbox: this.o.mailbox };
  }

  async unread(sinceHours: number, max: number) {
    const since = new Date(Date.now() - sinceHours * 3600_000).toISOString().replace(/\.\d+Z$/, "Z");
    const b = await this.soap(
      `<m:FindItem Traversal="Shallow">${this.msgShape()}` +
        `<m:IndexedPageItemView MaxEntriesReturned="${max}" Offset="0" BasePoint="Beginning"/>` +
        `<m:Restriction><t:And>` +
        `<t:IsEqualTo>${field("message:IsRead")}<t:FieldURIOrConstant><t:Constant Value="false"/></t:FieldURIOrConstant></t:IsEqualTo>` +
        `<t:IsGreaterThanOrEqualTo>${field("item:DateTimeReceived")}<t:FieldURIOrConstant><t:Constant Value="${since}"/></t:FieldURIOrConstant></t:IsGreaterThanOrEqualTo>` +
        `</t:And></m:Restriction>` +
        `<m:SortOrder><t:FieldOrder Order="Descending">${field("item:DateTimeReceived")}</t:FieldOrder></m:SortOrder>` +
        `<m:ParentFolderIds><t:DistinguishedFolderId Id="inbox"/></m:ParentFolderIds></m:FindItem>`,
    );
    return arr(this.one(b, "FindItem").RootFolder?.Items?.Message).map((m) => this.mail(m));
  }

  async search(query: string, max: number) {
    // QueryString takes Advanced Query Syntax (AQS), e.g. "from:alex subject:review". Exchange 2013 or later.
    const b = await this.soap(
      `<m:FindItem Traversal="Shallow">${this.msgShape()}` +
        `<m:IndexedPageItemView MaxEntriesReturned="${max}" Offset="0" BasePoint="Beginning"/>` +
        `<m:SortOrder><t:FieldOrder Order="Descending">${field("item:DateTimeReceived")}</t:FieldOrder></m:SortOrder>` +
        `<m:ParentFolderIds><t:DistinguishedFolderId Id="inbox"/><t:DistinguishedFolderId Id="sentitems"/></m:ParentFolderIds>` +
        `<m:QueryString>${xml(query)}</m:QueryString></m:FindItem>`,
    );
    return arr(this.one(b, "FindItem").RootFolder?.Items?.Message).map((m) => this.mail(m));
  }

  private async getItem(id: string, fields: string[]) {
    const b = await this.soap(
      `<m:GetItem><m:ItemShape><t:BaseShape>IdOnly</t:BaseShape><t:BodyType>Text</t:BodyType>` +
        `<t:AdditionalProperties>${fields.map(field).join("")}</t:AdditionalProperties></m:ItemShape>` +
        `<m:ItemIds><t:ItemId Id="${xml(id)}"/></m:ItemIds></m:GetItem>`,
    );
    const items = this.one(b, "GetItem").Items ?? {};
    const item = arr(items.Message ?? items.CalendarItem ?? items.MeetingRequest ?? items.Item)[0];
    if (!item) throw new Error("EWS GetItem: item not found");
    return item;
  }

  async getMessage(id: string): Promise<MailFull> {
    const m = await this.getItem(id, [
      "item:Subject", "message:From", "message:ToRecipients", "message:CcRecipients",
      "item:DateTimeReceived", "message:IsRead", "item:ConversationId", "item:Body",
    ]);
    const list = (x: any) => arr(x?.Mailbox).map((mb: any) => person(txt(mb.Name), txt(mb.EmailAddress))).join(", ");
    return { ...this.mail(m), to: list(m.ToRecipients), cc: list(m.CcRecipients), body: txt(m.Body) };
  }

  private event(e: any): EventSummary {
    const allDay = txt(e.IsAllDayEvent) === "true";
    const when = (v: any) => {
      const z = zonedFromInstant(txt(v), this.o.tz);
      return allDay ? z.slice(0, 10) : z;
    };
    return {
      eventId: e.ItemId?.["@_Id"],
      calendar: "Calendar",
      calendarId: "calendar",
      title: txt(e.Subject),
      start: when(e.Start),
      end: when(e.End),
      allDay,
      location: txt(e.Location) || undefined,
      organizer: person(txt(e.Organizer?.Mailbox?.Name), txt(e.Organizer?.Mailbox?.EmailAddress)) || undefined,
      showAs: txt(e.LegacyFreeBusyStatus) || undefined,
      uid: txt(e.UID) || undefined,
    };
  }

  private static readonly EVT = ["item:Subject", "calendar:Start", "calendar:End", "calendar:IsAllDayEvent", "calendar:Location", "calendar:Organizer", "calendar:UID", "calendar:LegacyFreeBusyStatus"];

  async agenda(start: Date, end: Date) {
    const b = await this.soap(
      `<m:FindItem Traversal="Shallow"><m:ItemShape><t:BaseShape>IdOnly</t:BaseShape><t:AdditionalProperties>${EwsOutlook.EVT.map(field).join("")}</t:AdditionalProperties></m:ItemShape>` +
        `<m:CalendarView MaxEntriesReturned="500" StartDate="${start.toISOString()}" EndDate="${end.toISOString()}"/>` +
        `<m:ParentFolderIds><t:DistinguishedFolderId Id="calendar"/></m:ParentFolderIds></m:FindItem>`,
    );
    const events = arr(this.one(b, "FindItem").RootFolder?.Items?.CalendarItem).map((e) => this.event(e));
    return { events: dedupeEvents(events), errors: [] };
  }

  async getEvent(id: string): Promise<EventFull> {
    const e = await this.getItem(id, [...EwsOutlook.EVT, "item:Body", "calendar:RequiredAttendees", "calendar:OptionalAttendees", "calendar:IsRecurring"]);
    const people = [...arr(e.RequiredAttendees?.Attendee), ...arr(e.OptionalAttendees?.Attendee)].map((a: any) =>
      person(txt(a.Mailbox?.Name), txt(a.Mailbox?.EmailAddress)),
    );
    return { ...this.event(e), description: txt(e.Body) || undefined, attendees: people, recurring: txt(e.IsRecurring) === "true" };
  }

  private boxes(tag: string, xs?: string[]) {
    if (!xs?.length) return "";
    return `<t:${tag}>${xs.map((a) => `<t:Mailbox><t:EmailAddress>${xml(a)}</t:EmailAddress></t:Mailbox>`).join("")}</t:${tag}>`;
  }

  private created(b: any) {
    const items = this.one(b, "CreateItem").Items ?? {};
    const item = arr(items.Message ?? items.CalendarItem)[0];
    return { id: item?.ItemId?.["@_Id"] as string | undefined };
  }

  private messageXml(d: DraftInput) {
    noLineBreaks(d.subject, ...d.to, ...(d.cc ?? []));
    if (d.replyToId) {
      return `<t:ReplyToItem>${this.boxes("ToRecipients", d.to)}${this.boxes("CcRecipients", d.cc)}<t:ReferenceItemId Id="${xml(d.replyToId)}"/><t:NewBodyContent BodyType="Text">${xml(d.body)}</t:NewBodyContent></t:ReplyToItem>`;
    }
    return `<t:Message><t:Subject>${xml(d.subject)}</t:Subject><t:Body BodyType="Text">${xml(d.body)}</t:Body>${this.boxes("ToRecipients", d.to)}${this.boxes("CcRecipients", d.cc)}</t:Message>`;
  }

  async createDraft(d: DraftInput) {
    const b = await this.soap(
      `<m:CreateItem MessageDisposition="SaveOnly"><m:SavedItemFolderId><t:DistinguishedFolderId Id="drafts"/></m:SavedItemFolderId>` +
        `<m:Items>${this.messageXml(d)}</m:Items></m:CreateItem>`,
    );
    return this.created(b);
  }

  async send(d: { draftId: string } | DraftInput) {
    if ("draftId" in d) {
      const it = await this.getItem(d.draftId, ["item:Subject"]);
      const key = it.ItemId?.["@_ChangeKey"];
      const b = await this.soap(
        `<m:SendItem SaveItemToFolder="true"><m:ItemIds><t:ItemId Id="${xml(d.draftId)}"${key ? ` ChangeKey="${xml(key)}"` : ""}/></m:ItemIds>` +
          `<m:SavedItemFolderId><t:DistinguishedFolderId Id="sentitems"/></m:SavedItemFolderId></m:SendItem>`,
      );
      this.one(b, "SendItem");
    } else {
      const b = await this.soap(
        `<m:CreateItem MessageDisposition="SendAndSaveCopy"><m:SavedItemFolderId><t:DistinguishedFolderId Id="sentitems"/></m:SavedItemFolderId>` +
          `<m:Items>${this.messageXml(d)}</m:Items></m:CreateItem>`,
      );
      this.one(b, "CreateItem");
    }
    return { sent: true as const };
  }

  async createEvent(e: NewEvent) {
    const allDay = isDate(e.start);
    const at = (v: string) => (isDate(v) ? zonedFromLocal(`${v}T00:00:00`, this.o.tz) : hasOffset(v) ? v : zonedFromLocal(v, this.o.tz));
    const end = allDay && (e.end === e.start || !isDate(e.end)) ? nextDay(e.start) : e.end;
    const folder = e.calendarId && e.calendarId !== "calendar" ? `<t:FolderId Id="${xml(e.calendarId)}"/>` : `<t:DistinguishedFolderId Id="calendar"/>`;
    // SendToNone and no attendees: a personal block only, nobody is invited.
    const b = await this.soap(
      `<m:CreateItem SendMeetingInvitations="SendToNone"><m:SavedItemFolderId>${folder}</m:SavedItemFolderId><m:Items><t:CalendarItem>` +
        `<t:Subject>${xml(e.title)}</t:Subject>` +
        (e.description ? `<t:Body BodyType="Text">${xml(e.description)}</t:Body>` : "") +
        `<t:Start>${xml(at(e.start))}</t:Start><t:End>${xml(at(end))}</t:End>` +
        `<t:IsAllDayEvent>${allDay}</t:IsAllDayEvent>` +
        (e.location ? `<t:Location>${xml(e.location)}</t:Location>` : "") +
        `</t:CalendarItem></m:Items></m:CreateItem>`,
    );
    return this.created(b);
  }
}
