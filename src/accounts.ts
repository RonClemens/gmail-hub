import { google } from "googleapis";
import type { gmail_v1, calendar_v3, drive_v3 } from "googleapis";

export interface Account {
  alias: string;
  email: string;
  refreshToken: string;
}

export const SCOPES = [
  "https://mail.google.com/",
  "https://www.googleapis.com/auth/calendar",
];

/** Added only when an account is authorized with /auth?alias=NAME&drive=1 (for the drive_* filing tools). */
export const DRIVE_SCOPE = "https://www.googleapis.com/auth/drive";

/** GMAIL_HUB_ACCOUNTS = JSON array: [{"alias":"main","email":"a@gmail.com","refreshToken":"..."}] */
export function loadAccounts(raw = process.env.GMAIL_HUB_ACCOUNTS): Account[] {
  if (!raw) return [];
  const parsed = JSON.parse(raw) as Account[];
  const seen = new Set<string>();
  for (const a of parsed) {
    if (!a.alias || !a.email || !a.refreshToken) {
      throw new Error("Each account needs alias, email, refreshToken");
    }
    if (seen.has(a.alias)) throw new Error(`Duplicate alias: ${a.alias}`);
    seen.add(a.alias);
  }
  return parsed;
}

export function oauthClient(redirectUri?: string) {
  const id = process.env.GOOGLE_CLIENT_ID;
  const secret = process.env.GOOGLE_CLIENT_SECRET;
  if (!id || !secret) throw new Error("GOOGLE_CLIENT_ID and GOOGLE_CLIENT_SECRET are required");
  return new google.auth.OAuth2(id, secret, redirectUri);
}

export interface Clients {
  account: Account;
  gmail: gmail_v1.Gmail;
  calendar: calendar_v3.Calendar;
  drive?: drive_v3.Drive;
  /** Current access token (used for Drive thumbnails). */
  accessToken?: () => Promise<string | undefined>;
}

export function clientsFor(account: Account): Clients {
  const auth = oauthClient();
  auth.setCredentials({ refresh_token: account.refreshToken });
  return {
    account,
    gmail: google.gmail({ version: "v1", auth }),
    calendar: google.calendar({ version: "v3", auth }),
    drive: google.drive({ version: "v3", auth }),
    accessToken: async () => (await auth.getAccessToken()).token ?? undefined,
  };
}

export function pick(accounts: Account[], aliases?: string[]): Account[] {
  if (!aliases || aliases.length === 0) return accounts;
  const wanted = new Set(aliases.map((a) => a.toLowerCase()));
  const chosen = accounts.filter(
    (a) => wanted.has(a.alias.toLowerCase()) || wanted.has(a.email.toLowerCase()),
  );
  if (chosen.length === 0) throw new Error(`No matching account for: ${aliases.join(", ")}`);
  return chosen;
}
