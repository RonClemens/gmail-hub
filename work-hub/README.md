# work-hub (optional)

A second, separate MCP server for a **work network**: Outlook mail and calendar plus Azure DevOps Server, with the
same tool names and result shapes as gmail-hub (`digest`, `search_mail`, `get_message`, `agenda`, `get_event`,
`create_draft`, `create_event`, `send_mail`), so the same digest and agenda habits carry over.

**It is off by default and never runs on Render.**
- The Render service builds and starts only the root package. This folder has its own `package.json` and isn't part of that build (a test checks this).
- The server refuses to start when `RENDER` is set, and refuses unless `WORK_HUB_ENABLED=1`.
- Each connection stays off until you configure it. Outlook and Azure DevOps start **read-only**; write tools don't even appear until you turn them on.
- This repo holds code and placeholders only (`example.local`). Real hostnames, tenant ids and tokens belong only in settings on your work machine.

> Whether you may run this on your work network, which backend you may use, and whether its output may go to your
> approved AI model are decisions for your IT team and ISSO. Get their OK first.

## Tools

| Area | Tools (read) | Tools (only when writes are on) |
|---|---|---|
| Both | `list_accounts`, `digest` (unread mail + your changed work items + PRs waiting on your vote) | |
| Outlook | `search_mail`, `get_message`, `agenda`, `get_event` | `create_draft`, `create_event` (personal blocks, nobody invited); `send_mail` needs `OUTLOOK_ALLOW_SEND=1` too |
| Azure DevOps | `ado_my_work`, `ado_query` (WIQL), `ado_get_work_item`, `ado_pull_requests`, `ado_get_pull_request` | `ado_add_comment`, `ado_update_work_item` |

There is no delete tool anywhere.

## Choosing the Outlook backend

| `OUTLOOK_PROVIDER` | Use when | Needs |
|---|---|---|
| `graph` (recommended) | Your mailbox is Microsoft 365, including GCC, GCC High or DoD | An app registration from IT (public client, delegated Mail and Calendar permissions). Sign in once with a device code. |
| `ews` | Your mailbox is on-premises Exchange (2013 or later) and it accepts Basic or token sign-in over https | The EWS address, your user name and a password or token |
| `com` | IT won't register an app, or Exchange only allows Windows sign-in | Windows with Outlook open and signed in. Drives your own Outlook through PowerShell. Fails if PowerShell runs in Constrained Language Mode. |
| `off` (default) | | |

If you don't know which applies, the Outlook "About" or account settings page, or IT, will tell you whether your
mailbox is Microsoft 365 (and which cloud) or on-premises Exchange.

## Setup on the work machine

1. **Get approval.** Ask IT/ISSO whether you may run a local Node.js program that reads your mail, calendar and Azure DevOps and hands it to your approved AI assistant.
2. **Bring the code over** the same way you vendor your public toolkit: a tagged `git archive` of this repo, checked and moved in through your approved path. You only need the `work-hub` folder.
3. **Install Node.js 20 or later** (an IT-approved build), then in the `work-hub` folder run `npm install` and `npm run build`. If the public npm registry is blocked, point npm at your company mirror (`npm config set registry <mirror URL>`). Dependencies are only `@modelcontextprotocol/sdk`, `zod` and `fast-xml-parser`.
4. **Internal certificates.** If your servers use a company or DoD certificate authority, set `NODE_EXTRA_CA_CERTS` to the CA bundle file. Node does not use a proxy on its own; work-hub talks to internal servers directly.
5. **Settings.** Copy `.env.example`, fill in the parts you use, and set them as environment variables in your MCP client's config (below). Keep secrets in files under your user profile and point at them with the `*_FILE` settings (`ADO_PAT_FILE`, `EWS_PASSWORD_FILE`, `WORK_HUB_SECRET_FILE`).

### Azure DevOps Server
1. In Azure DevOps: your profile picture → **Personal access tokens** → New token. Scopes: **Work Items (Read)** and **Code (Read)**. Add Work Items (Read & write) only if you'll turn on writes. Pick a short expiry.
2. Save the token in a file only you can read, e.g. `C:\Users\YOU\.work-hub\ado-pat.txt`.
3. Set `ADO_COLLECTION_URL` to the collection address you see in the browser, e.g. `https://ado.example.local/tfs/DefaultCollection`, and `ADO_PAT_FILE`.
4. `ADO_API_VERSION`: `6.0` for Azure DevOps Server 2020 (default), `7.0` or `7.1` for 2022. Use `5.0` for 2019.
5. Optional: `ADO_PROJECTS` limits which projects are searched for pull requests; `ADO_DONE_STATES` lists the states that count as finished in your process.
6. An `http://` collection address is refused unless `ADO_ALLOW_HTTP=1`, because the token would cross the network unencrypted.

### Outlook with `graph`
1. Ask IT for an **app registration** in your tenant: platform "Mobile and desktop", **Allow public client flows = Yes**, delegated permissions `User.Read`, `Mail.Read`, `Calendars.Read` (or the ReadWrite ones, plus `Mail.Send`, if you'll turn those on), and admin consent if your tenant requires it. Some tenants block the device-code sign-in with Conditional Access; IT can tell you.
2. Set `GRAPH_CLOUD` (`gcchigh` for GCC High, `dod` for DoD, `gcc` or `global` otherwise), `GRAPH_TENANT_ID`, `GRAPH_CLIENT_ID`.
3. Run `npm run login` with those settings. It shows a code and a Microsoft sign-in page to enter it on; sign in with your work account. The refresh token is saved to `GRAPH_TOKEN_FILE` (default `~/.work-hub/graph-token.json`, readable only by you).
4. If you later turn on writes or sending, run `npm run login` again so the token carries the new permissions.

### Outlook with `ews`
Set `EWS_URL` (usually `https://<mail server>/EWS/Exchange.asmx`), `EWS_AUTH=basic` with `EWS_USERNAME` and `EWS_PASSWORD_FILE`, or `EWS_AUTH=bearer` with `EWS_TOKEN_FILE`. `EWS_VERSION` defaults to `Exchange2013_SP1`. If you get a 401 and your Exchange only takes Windows sign-in (NTLM or Kerberos), use `com` instead.

### Outlook with `com`
Set `OUTLOOK_PROVIDER=com` and keep Outlook open. Nothing is stored. The first calls may show an Outlook "a program is trying to access" prompt if your antivirus status isn't reported to Outlook. Set `WORK_HUB_TIMEZONE` to the PC's own time zone.

## Connecting your AI client

**Continue (VS Code)**, in `config.yaml` (MCP tools work in Agent mode, with a model that supports tools):

```yaml
mcpServers:
  - name: work-hub
    command: node
    args:
      - C:/tools/work-hub/dist/index.js
    env:
      WORK_HUB_ENABLED: "1"
      WORK_HUB_TIMEZONE: America/New_York
      OUTLOOK_PROVIDER: graph
      GRAPH_CLOUD: gcchigh
      GRAPH_TENANT_ID: 00000000-0000-0000-0000-000000000000
      GRAPH_CLIENT_ID: 00000000-0000-0000-0000-000000000000
      ADO_COLLECTION_URL: https://ado.example.local/tfs/DefaultCollection
      ADO_PAT_FILE: C:/Users/YOU/.work-hub/ado-pat.txt
```

This uses the default **stdio** transport: the client starts work-hub itself and no network port is opened.
For a client that needs a URL instead, set `WORK_HUB_TRANSPORT=http` and `WORK_HUB_SECRET_FILE`; it listens on
`127.0.0.1:3333` only, at `http://127.0.0.1:3333/<secret>/mcp`.

Check it works by asking for `list_accounts`, then a `digest`.

## Turning things on, one at a time

| Setting | Effect |
|---|---|
| `OUTLOOK_ALLOW_WRITES=1` | adds `create_draft` and `create_event` |
| `OUTLOOK_ALLOW_SEND=1` (with writes) | adds `send_mail` |
| `ADO_ALLOW_WRITES=1` | adds `ado_add_comment` and `ado_update_work_item` (needs a read & write token) |

## What was and wasn't verified

The code was tested here against recorded-style responses for Microsoft Graph, Exchange EWS, Azure DevOps Server
and the PowerShell bridge (`npm test`). It has not been run against a real tenant, Exchange server, Azure DevOps
Server or Outlook on Windows. Expect to check the first run on each backend.

## Develop
`npm run dev` · `npm test` · `npm run typecheck`
