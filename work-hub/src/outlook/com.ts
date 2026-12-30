import { spawn } from "node:child_process";
import { hasOffset, isDate, nextDay, noLineBreaks, zonedFromLocal } from "../util.js";
import {
  type DraftInput,
  type EventFull,
  type EventSummary,
  type MailFull,
  type MailSummary,
  type NewEvent,
  type OutlookProvider,
  dedupeEvents,
} from "./types.js";

/**
 * Runs a fixed PowerShell script. Every value from a tool call goes in through environment variables (WH_*),
 * never into the script text, so nothing a caller passes can change what the script does.
 * The script is piped on stdin (`-Command -`) rather than -EncodedCommand, which endpoint security tools flag.
 */
export type PsRunner = (script: string, env: Record<string, string>) => Promise<string>;

export const runPowerShell =
  (exe = "powershell.exe", timeoutMs = 60_000): PsRunner =>
  (script, env) =>
    new Promise((resolve, reject) => {
      const p = spawn(exe, ["-NoLogo", "-NoProfile", "-NonInteractive", "-Command", "-"], {
        env: { ...process.env, ...env },
        windowsHide: true,
      });
      let out = "";
      let err = "";
      const timer = setTimeout(() => {
        p.kill();
        reject(new Error("Outlook did not answer within 60s. Is Outlook open and signed in?"));
      }, timeoutMs);
      p.stdout.on("data", (d) => (out += d));
      p.stderr.on("data", (d) => (err += d));
      p.on("error", (e) => {
        clearTimeout(timer);
        reject(new Error(`Could not start PowerShell (${e.message}). OUTLOOK_PROVIDER=com needs Windows with Outlook installed.`));
      });
      p.on("close", (code) => {
        clearTimeout(timer);
        if (code === 0) return resolve(out);
        const msg = err.trim().split(/\r?\n/)[0] ?? "";
        if (/language mode|cannot create type|ComObject/i.test(err)) {
          return reject(new Error("PowerShell on this machine won't start Outlook automation (likely Constrained Language Mode). Use OUTLOOK_PROVIDER=graph or ews instead."));
        }
        reject(new Error(`Outlook automation failed: ${msg || `exit code ${code}`}`));
      });
      p.stdin.end(`${PRELUDE}\n${script}\n`);
    });

const PRELUDE = String.raw`
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$ol = New-Object -ComObject Outlook.Application
$ns = $ol.GetNamespace('MAPI')
function T($d) { if ($d) { $d.ToString('yyyy-MM-ddTHH:mm:ss') } else { '' } }
function D($s) { [DateTime]::Parse($s, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::AssumeLocal) }
function Out($x) { ConvertTo-Json -InputObject @($x) -Depth 4 -Compress }
function Sender($m) { try { if ($m.SenderEmailType -eq 'EX') { $m.Sender.GetExchangeUser().PrimarySmtpAddress } else { $m.SenderEmailAddress } } catch { $m.SenderEmailAddress } }
function Mail($m, $full) {
  $o = [ordered]@{ id = $m.EntryID; conversationId = $m.ConversationID; fromName = $m.SenderName; fromAddress = (Sender $m);
    subject = $m.Subject; received = (T $m.ReceivedTime); unread = [bool]$m.UnRead }
  $b = [string]$m.Body
  if ($full) { $o.to = $m.To; $o.cc = $m.CC; $o.body = $b } else { $o.preview = $b.Substring(0, [Math]::Min(255, $b.Length)) }
  $o
}
function Appt($a, $full) {
  $o = [ordered]@{ id = $a.EntryID; title = $a.Subject; start = (T $a.Start); end = (T $a.End); allDay = [bool]$a.AllDayEvent;
    location = $a.Location; organizer = $a.Organizer; uid = $a.GlobalAppointmentID; busy = [int]$a.BusyStatus }
  if ($full) { $o.description = $a.Body; $o.attendees = $a.RequiredAttendees; $o.optional = $a.OptionalAttendees; $o.recurring = [bool]$a.IsRecurring }
  $o
}
`;

const SCRIPTS = {
  whoami: String.raw`$u = $ns.CurrentUser; Out ([ordered]@{ name = $u.Name; mailbox = $(try { $u.AddressEntry.GetExchangeUser().PrimarySmtpAddress } catch { $u.Address }) })`,
  unread: String.raw`
$since = (Get-Date).AddHours(-[int]$env:WH_HOURS)
$items = $ns.GetDefaultFolder(6).Items
$items.Sort('[ReceivedTime]', $true)
$r = $items.Restrict("[UnRead] = True AND [ReceivedTime] >= '" + $since.ToString('g') + "'")
$out = @(); foreach ($m in $r) { if ($out.Count -ge [int]$env:WH_MAX) { break }; if ($m.Class -eq 43) { $out += (Mail $m $false) } }
Out $out`,
  search: String.raw`
$q = $env:WH_QUERY.Replace("'", "''").Replace('%', '').Replace('"', '')
$f = "@SQL=""urn:schemas:httpmail:subject"" LIKE '%$q%' OR ""urn:schemas:httpmail:fromname"" LIKE '%$q%' OR ""urn:schemas:httpmail:textdescription"" LIKE '%$q%'"
$out = @()
foreach ($fid in 6, 5) {
  $items = $ns.GetDefaultFolder($fid).Items; $items.Sort('[ReceivedTime]', $true)
  foreach ($m in $items.Restrict($f)) { if ($out.Count -ge [int]$env:WH_MAX) { break }; if ($m.Class -eq 43) { $out += (Mail $m $false) } }
}
Out $out`,
  getMessage: String.raw`Out (Mail ($ns.GetItemFromID($env:WH_ID)) $true)`,
  agenda: String.raw`
$s = D $env:WH_START; $e = D $env:WH_END
$items = $ns.GetDefaultFolder(9).Items
$items.IncludeRecurrences = $true
$items.Sort('[Start]')
$r = $items.Restrict("[Start] < '" + $e.ToString('g') + "' AND [End] > '" + $s.ToString('g') + "'")
$out = @(); foreach ($a in $r) { if ($out.Count -ge 500) { break }; $out += (Appt $a $false) }
Out $out`,
  getEvent: String.raw`Out (Appt ($ns.GetItemFromID($env:WH_ID)) $true)`,
  draft: String.raw`
if ($env:WH_REPLY_TO) { $m = $ns.GetItemFromID($env:WH_REPLY_TO).Reply(); $m.Body = $env:WH_BODY + [Environment]::NewLine + [Environment]::NewLine + $m.Body }
else { $m = $ol.CreateItem(0); $m.Subject = $env:WH_SUBJECT; $m.Body = $env:WH_BODY }
if ($env:WH_TO) { $m.To = $env:WH_TO }
if ($env:WH_CC) { $m.CC = $env:WH_CC }
$m.Save()
if ($env:WH_SEND -eq '1') { $m.Send(); Out ([ordered]@{ sent = $true }) } else { Out ([ordered]@{ id = $m.EntryID }) }`,
  sendDraft: String.raw`$ns.GetItemFromID($env:WH_ID).Send(); Out ([ordered]@{ sent = $true })`,
  event: String.raw`
$a = $ol.CreateItem(1)
$a.Subject = $env:WH_TITLE
$a.Start = D $env:WH_START
$a.End = D $env:WH_END
$a.AllDayEvent = ($env:WH_ALLDAY -eq '1')
if ($env:WH_LOCATION) { $a.Location = $env:WH_LOCATION }
if ($env:WH_BODY) { $a.Body = $env:WH_BODY }
$a.ReminderSet = $false
$a.Save()
Out ([ordered]@{ id = $a.EntryID })`,
};
export const COM_SCRIPTS = SCRIPTS;

const BUSY = ["free", "tentative", "busy", "oof", "workingElsewhere"];

/** Drives the Outlook desktop client already signed in on this Windows PC. No app registration or stored password. */
export class ComOutlook implements OutlookProvider {
  readonly kind = "com" as const;
  constructor(private readonly o: { tz: string; run?: PsRunner }) {}

  private async run(name: keyof typeof SCRIPTS, env: Record<string, string> = {}): Promise<any[]> {
    const out = await (this.o.run ?? runPowerShell())(SCRIPTS[name], env);
    const j = JSON.parse(out.trim() || "[]");
    return Array.isArray(j) ? j : [j];
  }

  private local = (v?: string) => (v ? zonedFromLocal(v, this.o.tz) : "");

  private mail(m: any): MailSummary {
    const from = m.fromName && m.fromAddress && m.fromName !== m.fromAddress ? `${m.fromName} <${m.fromAddress}>` : (m.fromAddress || m.fromName || "");
    return {
      id: m.id,
      conversationId: m.conversationId || undefined,
      from,
      subject: m.subject ?? "",
      received: this.local(m.received),
      preview: m.preview,
      unread: m.unread,
    };
  }

  private event(a: any): EventSummary {
    return {
      eventId: a.id,
      calendar: "Calendar",
      title: a.title ?? "",
      start: a.allDay ? String(a.start).slice(0, 10) : this.local(a.start),
      end: a.allDay ? String(a.end).slice(0, 10) : this.local(a.end),
      allDay: !!a.allDay,
      location: a.location || undefined,
      organizer: a.organizer || undefined,
      showAs: BUSY[a.busy] ?? undefined,
      uid: a.uid || undefined,
    };
  }

  async whoami() {
    const [u] = await this.run("whoami");
    return { mailbox: u?.mailbox, name: u?.name };
  }
  async unread(sinceHours: number, max: number) {
    return (await this.run("unread", { WH_HOURS: String(sinceHours), WH_MAX: String(max) })).map((m) => this.mail(m));
  }
  async search(query: string, max: number) {
    return (await this.run("search", { WH_QUERY: query, WH_MAX: String(max) })).map((m) => this.mail(m));
  }
  async getMessage(id: string): Promise<MailFull> {
    const [m] = await this.run("getMessage", { WH_ID: id });
    return { ...this.mail(m), to: m.to ?? "", cc: m.cc ?? "", body: m.body ?? "" };
  }
  async agenda(start: Date, end: Date) {
    // Outlook's Restrict works in this PC's local time.
    const fmt = (d: Date) => new Date(d.getTime() - d.getTimezoneOffset() * 60000).toISOString().slice(0, 19);
    const rows = await this.run("agenda", { WH_START: fmt(start), WH_END: fmt(end) });
    return { events: dedupeEvents(rows.map((a) => this.event(a))), errors: [] };
  }
  async getEvent(id: string): Promise<EventFull> {
    const [a] = await this.run("getEvent", { WH_ID: id });
    const people = [a.attendees, a.optional].filter(Boolean).join("; ").split(/;\s*/).filter(Boolean);
    return { ...this.event(a), description: a.description || undefined, attendees: people, recurring: !!a.recurring };
  }
  private draftEnv(d: DraftInput, send: boolean) {
    noLineBreaks(d.subject, ...d.to, ...(d.cc ?? []));
    return {
      WH_SUBJECT: d.subject,
      WH_BODY: d.body,
      WH_TO: d.to.join("; "),
      WH_CC: (d.cc ?? []).join("; "),
      WH_REPLY_TO: d.replyToId ?? "",
      WH_SEND: send ? "1" : "0",
    };
  }
  async createDraft(d: DraftInput) {
    const [r] = await this.run("draft", this.draftEnv(d, false));
    return { id: r?.id };
  }
  async send(d: { draftId: string } | DraftInput) {
    if ("draftId" in d) await this.run("sendDraft", { WH_ID: d.draftId });
    else await this.run("draft", this.draftEnv(d, true));
    return { sent: true as const };
  }
  async createEvent(e: NewEvent) {
    if (e.calendarId) throw new Error("OUTLOOK_PROVIDER=com adds events to your default calendar only; leave calendarId out.");
    const allDay = isDate(e.start);
    // Convert to this PC's local wall time, which is what Outlook expects.
    const local = (v: string) => {
      if (isDate(v)) return `${v}T00:00:00`;
      if (!hasOffset(v)) return v;
      const d = new Date(v);
      return new Date(d.getTime() - d.getTimezoneOffset() * 60000).toISOString().slice(0, 19);
    };
    const end = allDay && (e.end === e.start || !isDate(e.end)) ? nextDay(e.start) : e.end;
    const [r] = await this.run("event", {
      WH_TITLE: e.title,
      WH_START: local(e.start),
      WH_END: local(end),
      WH_ALLDAY: allDay ? "1" : "0",
      WH_LOCATION: e.location ?? "",
      WH_BODY: e.description ?? "",
    });
    return { id: r?.id };
  }
}
