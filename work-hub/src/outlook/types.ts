/** One shape for every Outlook backend, so the tools (and any digest skill) don't care which one is in use. */
export type MailSummary = {
  id: string;
  conversationId?: string;
  from: string;
  subject: string;
  received: string; // local time with offset
  preview?: string;
  unread?: boolean;
  link?: string;
};
export type MailFull = MailSummary & { to: string; cc: string; body: string };

export type EventSummary = {
  eventId: string;
  calendar?: string;
  calendarId?: string;
  title: string;
  start: string; // YYYY-MM-DD when allDay, else local time with offset
  end: string;
  allDay: boolean;
  location?: string;
  organizer?: string;
  showAs?: string;
  link?: string;
  uid?: string;
};
export type EventFull = EventSummary & { description?: string; attendees?: string[]; recurring?: boolean };

export type DraftInput = { to: string[]; cc?: string[]; subject: string; body: string; replyToId?: string };
export type NewEvent = {
  title: string;
  start: string; // YYYY-MM-DD (all day) or ISO date-time; with no offset it is read as WORK_HUB_TIMEZONE
  end: string;
  description?: string;
  location?: string;
  calendarId?: string;
};

export interface OutlookProvider {
  readonly kind: "graph" | "ews" | "com";
  whoami(): Promise<{ mailbox?: string; name?: string }>;
  unread(sinceHours: number, max: number): Promise<MailSummary[]>;
  search(query: string, max: number): Promise<MailSummary[]>;
  getMessage(id: string): Promise<MailFull>;
  agenda(start: Date, end: Date): Promise<{ events: EventSummary[]; errors: string[] }>;
  getEvent(id: string): Promise<EventFull>;
  createDraft(d: DraftInput): Promise<{ id?: string; link?: string }>;
  send(d: { draftId: string } | DraftInput): Promise<{ sent: true }>;
  createEvent(e: NewEvent): Promise<{ id?: string; link?: string }>;
}

export const person = (name?: string | null, address?: string | null) =>
  name && address && name !== address ? `${name} <${address}>` : (address ?? name ?? "");

/** Drop repeats of one meeting seen on two calendars; two separate events with the same title and time both stay. */
export function dedupeEvents(events: EventSummary[]): EventSummary[] {
  const seen = new Set<string>();
  return events
    .sort((a, b) => a.start.localeCompare(b.start))
    .filter((e) => {
      const k = e.uid ? `${e.uid}|${e.start}` : `${e.calendarId}|${e.eventId}`;
      if (seen.has(k)) return false;
      seen.add(k);
      return true;
    });
}
