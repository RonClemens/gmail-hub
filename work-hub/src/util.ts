export const ok = (data: unknown) => ({
  content: [{ type: "text" as const, text: JSON.stringify(data, null, 2) }],
});
export const fail = (e: unknown) => ({
  isError: true,
  content: [{ type: "text" as const, text: `Error: ${e instanceof Error ? e.message : String(e)}` }],
});

export type Fetch = typeof fetch;

export class HttpError extends Error {
  constructor(
    message: string,
    readonly status: number,
  ) {
    super(message);
  }
}

/** fetch with a timeout. Never logs or echoes request headers (they carry credentials). */
export async function request(f: Fetch, url: string, init: RequestInit = {}, timeoutMs = 30_000): Promise<Response> {
  const ctl = new AbortController();
  const timer = setTimeout(() => ctl.abort(), timeoutMs);
  try {
    return await f(url, { ...init, signal: ctl.signal });
  } catch (e) {
    if (ctl.signal.aborted) throw new Error(`Timed out after ${timeoutMs / 1000}s calling ${new URL(url).host}`);
    throw new Error(`Could not reach ${new URL(url).host}: ${e instanceof Error ? (e.cause as Error)?.message ?? e.message : e}`);
  } finally {
    clearTimeout(timer);
  }
}

/** Run each task; one failing source never hides the others. */
export async function settle<T>(tasks: { name: string; run: () => Promise<T> }[]) {
  const s = await Promise.allSettled(tasks.map((t) => t.run()));
  const results: T[] = [];
  const errors: { source: string; error: string }[] = [];
  s.forEach((r, i) => {
    if (r.status === "fulfilled") results.push(r.value);
    else errors.push({ source: tasks[i].name, error: String(r.reason?.message ?? r.reason) });
  });
  return { results, errors };
}

export function stripHtml(html: string): string {
  return html
    .replace(/<(style|script)[\s\S]*?<\/\1>/gi, "")
    .replace(/<br\s*\/?>/gi, "\n")
    .replace(/<\/(p|div|tr|li)>/gi, "\n")
    .replace(/<[^>]+>/g, "")
    .replace(/&nbsp;/g, " ")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&#39;/g, "'")
    .replace(/&amp;/g, "&")
    .replace(/[ \t]+\n/g, "\n")
    .replace(/\n{3,}/g, "\n\n")
    .trim();
}

/** Return part of a long text with a note on how to read the rest (same shape as gmail-hub). */
export function clip(text: string, max = 30000, offset = 0): string {
  const end = offset + max;
  const slice = text.slice(offset, end);
  const head = offset > 0 ? `[continuing from character ${offset} of ${text.length}]\n` : "";
  return end < text.length
    ? `${head}${slice}\n[truncated: showing characters ${offset}-${end} of ${text.length}; call again with offset=${end} to continue, or a larger maxChars]`
    : head + slice;
}

/** Reject values that could inject headers or break out of a field. */
export function noLineBreaks(...values: (string | undefined)[]) {
  for (const v of values) if (v && /[\r\n]/.test(v)) throw new Error("Addresses and subjects must not contain line breaks");
}

// ---------- time zones ----------

function offsetMinutes(at: Date, tz: string): number {
  const p = Object.fromEntries(
    new Intl.DateTimeFormat("en-US", {
      timeZone: tz,
      hourCycle: "h23",
      year: "numeric",
      month: "2-digit",
      day: "2-digit",
      hour: "2-digit",
      minute: "2-digit",
      second: "2-digit",
    })
      .formatToParts(at)
      .map((x) => [x.type, x.value]),
  );
  const asUtc = Date.UTC(+p.year, +p.month - 1, +p.day, +p.hour, +p.minute, +p.second);
  return Math.round((asUtc - Math.floor(at.getTime() / 1000) * 1000) / 60000);
}

function format(localMs: number, off: number): string {
  const base = new Date(localMs).toISOString().slice(0, 19);
  const a = Math.abs(off);
  return `${base}${off >= 0 ? "+" : "-"}${String(Math.floor(a / 60)).padStart(2, "0")}:${String(a % 60).padStart(2, "0")}`;
}

/** An instant (e.g. "2026-12-30T11:00:00Z") as local time with offset in tz ("2026-12-30T06:00:00-05:00"). */
export function zonedFromInstant(iso: string, tz: string): string {
  const d = new Date(iso);
  if (Number.isNaN(d.getTime())) return iso;
  const off = offsetMinutes(d, tz);
  return format(d.getTime() + off * 60000, off);
}

/** A wall-clock time in tz with no offset (e.g. "2026-12-30T06:00:00.0000000") with its offset added. */
export function zonedFromLocal(local: string, tz: string): string {
  const m = local.match(/^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2})(?::(\d{2}))?/);
  if (!m) return local;
  const naive = Date.UTC(+m[1], +m[2] - 1, +m[3], +m[4], +m[5], +(m[6] ?? 0));
  let off = offsetMinutes(new Date(naive), tz);
  off = offsetMinutes(new Date(naive - off * 60000), tz);
  return format(naive, off);
}

export const hasOffset = (s: string) => /(Z|[+-]\d{2}:?\d{2})$/i.test(s);
export const isDate = (s: string) => /^\d{4}-\d{2}-\d{2}$/.test(s);

/** The day after a YYYY-MM-DD date. */
export function nextDay(date: string): string {
  const d = new Date(`${date}T00:00:00Z`);
  d.setUTCDate(d.getUTCDate() + 1);
  return d.toISOString().slice(0, 10);
}
