# gmail-hub-mcp

One MCP server that reads and manages several Gmail accounts and their calendars as a single view.
Tools: `list_accounts`, `search_mail`, `digest`, `read_thread`, `agenda` (read);
`send_mail`, `create_draft`, `modify_messages`, `list_labels`, `trash_messages`, `create_event`, `delete_event` (write).
No permanent-delete tool exists.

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

## Develop
`npm run dev` · `npm test` (mock tests, no Google access needed) · `npm run typecheck`
