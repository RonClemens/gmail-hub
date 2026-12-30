/** A fake fetch that records requests and answers from a list of handlers. */
export type Call = { url: string; method: string; headers: Record<string, string>; body?: string };
export function fakeFetch(handler: (c: Call) => { status?: number; json?: unknown; text?: string }) {
  const calls: Call[] = [];
  const f = (async (url: string, init: RequestInit = {}) => {
    const c: Call = { url: String(url), method: init.method ?? "GET", headers: (init.headers ?? {}) as Record<string, string>, body: init.body as string | undefined };
    calls.push(c);
    const r = handler(c);
    const status = r.status ?? 200;
    const text = r.text ?? (r.json !== undefined ? JSON.stringify(r.json) : "");
    return new Response(status === 204 ? null : text, { status, headers: { "Content-Type": r.text ? "text/xml" : "application/json" } });
  }) as unknown as typeof fetch;
  return { f, calls };
}
