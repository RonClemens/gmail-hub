import { mkdir, readFile, rename, writeFile } from "node:fs/promises";
import { dirname } from "node:path";
import { type Fetch, request } from "../util.js";

/** Microsoft cloud endpoints. GCC (moderate) uses the commercial endpoints; GCC High and DoD use the .us ones. */
export const CLOUDS = {
  global: { login: "https://login.microsoftonline.com", graph: "https://graph.microsoft.com" },
  gcc: { login: "https://login.microsoftonline.com", graph: "https://graph.microsoft.com" },
  gcchigh: { login: "https://login.microsoftonline.us", graph: "https://graph.microsoft.us" },
  dod: { login: "https://login.microsoftonline.us", graph: "https://dod-graph.microsoft.us" },
} as const;
export type Cloud = keyof typeof CLOUDS;

/** Delegated scopes: read-only unless writes or sending are turned on. */
export function graphScopes(cloud: Cloud, writes: boolean, send: boolean): string[] {
  const g = CLOUDS[cloud].graph;
  const s = ["offline_access", `${g}/User.Read`];
  s.push(writes ? `${g}/Mail.ReadWrite` : `${g}/Mail.Read`);
  s.push(writes ? `${g}/Calendars.ReadWrite` : `${g}/Calendars.Read`);
  if (send) s.push(`${g}/Mail.Send`);
  return s;
}

type Cache = { refreshToken: string; accessToken?: string; expiresAt?: number; scope?: string };

export type GraphAuthOptions = {
  cloud: Cloud;
  tenantId: string;
  clientId: string;
  scopes: string[];
  cacheFile: string;
  fetch?: Fetch;
};

/**
 * Device-code sign-in (no browser redirect or client secret needed) with the refresh token kept in a local file
 * readable only by the current user. Run `npm run login` once; the server then refreshes on its own.
 */
export class GraphAuth {
  private cache?: Cache;
  private readonly f: Fetch;
  constructor(private readonly o: GraphAuthOptions) {
    this.f = o.fetch ?? fetch;
  }
  private get tokenUrl() {
    return `${CLOUDS[this.o.cloud].login}/${encodeURIComponent(this.o.tenantId)}/oauth2/v2.0/token`;
  }

  private async post(url: string, form: Record<string, string>) {
    const r = await request(this.f, url, {
      method: "POST",
      headers: { "Content-Type": "application/x-www-form-urlencoded" },
      body: new URLSearchParams(form).toString(),
    });
    const j: any = await r.json().catch(() => ({}));
    return { status: r.status, j };
  }

  private async load(): Promise<Cache | undefined> {
    if (this.cache) return this.cache;
    try {
      this.cache = JSON.parse(await readFile(this.o.cacheFile, "utf8"));
    } catch {
      this.cache = undefined;
    }
    return this.cache;
  }

  private async save(c: Cache) {
    this.cache = c;
    await mkdir(dirname(this.o.cacheFile), { recursive: true, mode: 0o700 });
    const tmp = `${this.o.cacheFile}.tmp`;
    await writeFile(tmp, JSON.stringify(c), { mode: 0o600 });
    await rename(tmp, this.o.cacheFile);
  }

  private keep(j: any, old?: Cache): Cache {
    return {
      refreshToken: j.refresh_token ?? old?.refreshToken,
      accessToken: j.access_token,
      expiresAt: Date.now() + Number(j.expires_in ?? 3600) * 1000,
      scope: j.scope,
    };
  }

  /** A valid access token, refreshed when it has under a minute left. */
  async token(): Promise<string> {
    const c = await this.load();
    if (!c?.refreshToken) throw new Error("Outlook (Graph) isn't signed in yet. Run `npm run login` in the work-hub folder.");
    if (c.accessToken && (c.expiresAt ?? 0) - Date.now() > 60_000) return c.accessToken;
    const { status, j } = await this.post(this.tokenUrl, {
      grant_type: "refresh_token",
      client_id: this.o.clientId,
      refresh_token: c.refreshToken,
      scope: this.o.scopes.join(" "),
    });
    if (status !== 200 || !j.access_token) {
      throw new Error(
        `Outlook (Graph) sign-in expired or was revoked (${j.error ?? status}). Run \`npm run login\` again.`,
      );
    }
    await this.save(this.keep(j, c));
    return j.access_token;
  }

  /** Interactive sign-in: prints a code to enter at the Microsoft device login page, then waits. */
  async deviceLogin(print: (msg: string) => void, sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))) {
    const base = `${CLOUDS[this.o.cloud].login}/${encodeURIComponent(this.o.tenantId)}/oauth2/v2.0`;
    const start = await this.post(`${base}/devicecode`, { client_id: this.o.clientId, scope: this.o.scopes.join(" ") });
    if (start.status !== 200 || !start.j.device_code) {
      throw new Error(`Device sign-in could not start: ${start.j.error_description ?? start.j.error ?? start.status}`);
    }
    print(start.j.message ?? `Open ${start.j.verification_uri} and enter ${start.j.user_code}`);
    let interval = Number(start.j.interval ?? 5) * 1000;
    const until = Date.now() + Number(start.j.expires_in ?? 900) * 1000;
    while (Date.now() < until) {
      await sleep(interval);
      const { status, j } = await this.post(this.tokenUrl, {
        grant_type: "urn:ietf:params:oauth:grant-type:device_code",
        client_id: this.o.clientId,
        device_code: start.j.device_code,
      });
      if (status === 200 && j.access_token) {
        await this.save(this.keep(j));
        return;
      }
      if (j.error === "authorization_pending") continue;
      if (j.error === "slow_down") {
        interval += 5000;
        continue;
      }
      throw new Error(`Sign-in failed: ${j.error_description ?? j.error ?? status}`);
    }
    throw new Error("Sign-in timed out. Run `npm run login` again.");
  }
}
