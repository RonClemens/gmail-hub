import { z } from "zod";
import type { gmail_v1 } from "googleapis";
import type { Account } from "./accounts.js";

export const ok = (data: unknown) => ({
  content: [{ type: "text" as const, text: JSON.stringify(data, null, 2) }],
});
export const fail = (e: unknown) => ({
  isError: true,
  content: [{ type: "text" as const, text: `Error: ${e instanceof Error ? e.message : String(e)}` }],
});

/** Run fn for each account in parallel; one failing account never hides the others. */
export async function perAccount<T>(accounts: Account[], fn: (a: Account) => Promise<T>) {
  const settled = await Promise.allSettled(accounts.map(fn));
  const results: T[] = [];
  const errors: { account: string; error: string }[] = [];
  settled.forEach((s, i) => {
    if (s.status === "fulfilled") results.push(s.value);
    else errors.push({ account: accounts[i].alias, error: String(s.reason?.message ?? s.reason) });
  });
  return { results, errors };
}

export const accountsArg = z
  .array(z.string())
  .optional()
  .describe("Account aliases or emails to include. Omit for all accounts.");

/** Map with bounded concurrency (Gmail rate-limits bursts of per-message calls). */
export async function mapLimit<T, R>(items: T[], limit: number, fn: (x: T, i: number) => Promise<R>): Promise<R[]> {
  const out = new Array<R>(items.length);
  let next = 0;
  const workers = Array.from({ length: Math.min(limit, items.length) }, async () => {
    while (true) {
      const i = next++;
      if (i >= items.length) return;
      out[i] = await fn(items[i], i);
    }
  });
  await Promise.all(workers);
  return out;
}

/** Collect message ids for a query, paging up to maxIds. Cheap: ids only. */
export async function collectIds(
  gmail: gmail_v1.Gmail,
  q: string,
  maxIds: number,
): Promise<{ ids: string[]; truncated: boolean }> {
  const ids: string[] = [];
  let pageToken: string | undefined;
  do {
    const r = await gmail.users.messages.list({
      userId: "me",
      q,
      maxResults: Math.min(500, maxIds - ids.length),
      pageToken,
    });
    for (const m of r.data.messages ?? []) if (m.id) ids.push(m.id);
    pageToken = r.data.nextPageToken ?? undefined;
  } while (pageToken && ids.length < maxIds);
  return { ids, truncated: Boolean(pageToken) };
}

/** Calendar start/end: YYYY-MM-DD means all-day, anything else is an RFC3339 dateTime. */
export function eventTime(value: string, timeZone: string) {
  return /^\d{4}-\d{2}-\d{2}$/.test(value) ? { date: value } : { dateTime: value, timeZone };
}

/** Accept "FREQ=WEEKLY;BYDAY=MO" or full "RRULE:..." / "EXDATE:..." lines; Google wants the prefixed form. */
export function normRecurrence(rules?: string[]): string[] | undefined {
  if (!rules) return undefined;
  return rules.map((r) => {
    const s = r.trim();
    return /^(RRULE|EXRULE|RDATE|EXDATE)[:;]/i.test(s) ? s : `RRULE:${s}`;
  });
}

export const recurrenceArg = z
  .array(z.string())
  .optional()
  .describe(
    "Repeat rules (RFC 5545), e.g. ['RRULE:FREQ=WEEKLY;BYDAY=MO,WE;UNTIL=20270601T000000Z'] or ['FREQ=DAILY;COUNT=10']. RRULE: is added if missing. EXDATE/RDATE lines are allowed.",
  );
