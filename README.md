# gmail-hub-mcp

One MCP server that reads and manages several Gmail accounts and their calendars as a single view.
Tools (29, plus 9 filing tools per file store when configured: Nextcloud and/or Google Drive):
- Read: `list_accounts`, `search_mail` (paged, with estimates), `count_mail` (exact), `top_senders`, `digest`, `read_thread`, `get_message`, `list_labels`, `list_drafts`, `get_draft`, `agenda`, `get_event`.
- Write: `send_mail`, `forward_message`, `create_draft`, `update_draft`, `delete_draft`, `modify_messages`, `modify_threads`, `trash_messages`, `trash_threads`, `untrash_messages`, `create_label`, `update_label`, `delete_label`, `create_event`, `update_event`, `delete_event`.
- Bulk: `modify_by_query` (label or trash everything matching a query; dry run by default).
No permanent-delete tool exists.
- Nextcloud (optional, only when the `NEXTCLOUD_*` env vars are set): `nc_list`, `nc_search`, `nc_read`, `nc_mkdir`, `nc_move`, `nc_rename`, `nc_tag`, `nc_list_tags`, `nc_save_attachment`. No delete tool.
- Google Drive (optional, only when `FILING_DRIVE_ACCOUNT` is set): the same nine tools named `drive_*`. No delete tool, and Drive moves and saves never replace an existing file.

### Nextcloud filing
Lets Claude read what lands in a Nextcloud folder (phone scans, photos, downloads) and file it.
- `nc_list` / `nc_search` browse and find files (search by part of a name, content type such as `image/`, or modified-after date).
- `nc_read` returns text files as text, photos as images (photos over ~3.5 MB come back as a server preview), and PDFs as the document plus a page-1 preview where the server renders PDF previews.
- `nc_mkdir`, `nc_move` (rename while moving; never overwrites unless `overwrite=true`; makes missing folders), `nc_rename`.
- `nc_tag` adds or removes collaborative tags (creates missing ones); `nc_list_tags`.
- `nc_save_attachment` copies a Gmail attachment from any hub account into a Nextcloud folder (default `/Inbox`), adding ` (2)` on a name clash.

Setup:
1. In Nextcloud: Settings → Security → Devices & sessions → create an app password (e.g. "gmail-hub").
2. In Render set `NEXTCLOUD_URL` (https only, e.g. `https://you.your-storageshare.de`), `NEXTCLOUD_USER`, `NEXTCLOUD_APP_PASSWORD`.
   Optional `NEXTCLOUD_ROOT` (e.g. `/Filing`) confines every tool to that folder.
3. Redeploy and reconnect the connector so Claude sees the new tools.
The app password can be revoked in Nextcloud at any time without changing your login password.

### Google Drive filing
The same tools, named `drive_*`, on one account's Google Drive. Paths are folder names under a top folder in My Drive
(default `Filing`, created on first use), so the same paths work on Nextcloud later.
Tags are kept in each file's `tags` property. Drive makes thumbnails for photos and PDFs, which `drive_read` returns as previews.

Setup:
1. Google Cloud: enable the **Google Drive API** in the same project. In Testing mode the account must still be a test user.
2. Re-authorize that account with Drive access: open `https://YOUR-SERVICE.onrender.com/MCP_SECRET/auth?alias=main&drive=1`,
   approve, and replace that account's object in `GMAIL_HUB_ACCOUNTS` with the new one (it now carries the Drive scope).
   Other accounts are untouched; plain `/auth?alias=NAME` never asks for Drive.
3. Set `FILING_DRIVE_ACCOUNT=main` (alias or email) and optionally `FILING_DRIVE_ROOT` (top folder name). Redeploy and reconnect.

### Calendar
- `agenda` lists events (title, time, location) with their `eventId` and `calendarId`.
- `get_event` returns one event in full: description, location, recurrence, attendees, organizer.
- `create_event` adds to the primary calendar by default; pass `calendarId` for another calendar and `recurrence` (RFC 5545 lines such as `RRULE:FREQ=WEEKLY;BYDAY=MO`; the `RRULE:` prefix is added if missing) for a repeating event.
- `update_event` patches only the fields you pass (title, start, end, description, location, recurrence), keeping the same event and link. Guests are not notified unless `sendUpdates` is `all` or `externalOnly`.

## Setup

### 1. Google Cloud (once)
1. console.cloud.google.com → new project → enable **Gmail API** and **Google Calendar API**.
2. OAuth consent screen → External. Add the scopes `https://mail.google.com/` and `.../auth/calendar`.
3. **Publish the app ("In production").** In "Testing" status Google expires refresh tokens after 7 days.
   Unverified apps show a warning screen (Advanced → continue) and are limited to 100 users, which is fine for personal use.
4. Credentials → Create OAuth client ID → **Web application**.
   Authorized redirect URI: `https://YOUR-SERVICE.onrender.com/oauth/callback`.

### 2. Render
1. Push this folder to a private GitHub repo. In Render: New → Blueprint (uses `render.yaml`).
2. Set `BASE_URL`, `GOOGLE_CLIENT_ID`, `GOOGLE_CLIENT_SECRET`. `MCP_SECRET` is generated; copy its value.
3. Leave `GMAIL_HUB_ACCOUNTS` as `[]` for now.

### 3. Authorize each account (works from a phone browser)
Open `https://YOUR-SERVICE.onrender.com/MCP_SECRET/auth?alias=main`, sign in, approve.
The page shows a JSON object. Collect one per account into the array in `GMAIL_HUB_ACCOUNTS`:
`[{"alias":"main","email":"...","refreshToken":"..."}, {...}]`, save, and let Render redeploy.
Repeat with a different `alias` for each account.

### 4. Add to Claude
Settings → Connectors → Add custom connector → URL:
`https://YOUR-SERVICE.onrender.com/MCP_SECRET/mcp`

## Security notes
- The secret in the URL is the only credential, and the server has full mail and calendar access. Treat the URL like a password.
  If it leaks, change `MCP_SECRET` in Render and update the connector URL.
- Refresh tokens live only in Render env vars. Nothing is written to disk.
- Header injection is blocked in outgoing mail. Claude asks you before tool calls that change things, depending on your connector permission settings.

## Work network (optional, separate)
`work-hub/` is a separate MCP server with the same tool shape for Outlook (Microsoft Graph, Exchange EWS or the
Outlook desktop client) and Azure DevOps Server. It is off by default, isn't built or started by the Render
service, and refuses to run on Render. Setup is in `work-hub/README.md`.

## Develop
`npm run dev` · `npm test` (mock tests, no Google access needed) · `npm run typecheck`
