# outlook-mcp

An [MCP](https://modelcontextprotocol.io) server for Outlook mail and calendar, running on Cloudflare Workers at
[outlookmcp.nasus.dev](https://outlookmcp.nasus.dev). It talks to Microsoft Graph as the signed-in user and works with
Microsoft 365 work or school accounts and personal Outlook.com accounts. It is stateless: every request carries an
encrypted token, and nothing is stored.

Users sign in with **Microsoft's own Outlook Mobile app** (client id `27922004-5251-4030-b22d-91ecd9a37ea4`), so
no Azure app of your own is needed and organisations that require admin approval for third-party apps (such as
universities) still allow it. The client, its endpoints, redirect address and scopes are all `vars` in
`wrangler.jsonc` (see [Configuration](#configuration)). It is a public client with no secret. Its registered redirect
URI is the app's own `msauth://com.microsoft.office.outlook/…` scheme (the Android package and signing hash), which
nothing listens on, so the server offers two sign-ins that fit it:

- **Sign-in code** (device code flow): the page shows a short code to enter at microsoft.com/devicelogin and notices
  by itself when the user is done.
- **Browser sign-in** (authorization code with PKCE): the user signs in, Microsoft sends the browser to
  `msauth://com.microsoft.office.outlook/…?code=…` (which does not load), and the user pastes that address back.

Either way the server receives a Microsoft refresh token, seals it (AES-256-GCM) into its own token, and forgets it.
Microsoft's consent screen names Outlook. This client accepts work or school accounts only; for personal Microsoft
accounts, or an organisation that restricts even first-party apps, point the `MICROSOFT_*` vars at an app
registration of your own (a public client with your redirect URI and device code flow enabled).

## Connect an agent

Add a remote MCP server (Streamable HTTP) at `https://<your-host>/mcp`, and authenticate in one of two ways.

**OAuth** (recommended), for any client that supports it (Claude Code, Codex, opencode, ChatGPT, claude.ai
connectors). Add just the URL. The client opens the consent page on this server, where the user signs in to
Microsoft; the client then receives an encrypted access token. Use dynamic client registration, or leave the client
ID and secret empty.

```sh
claude mcp add --transport http outlook https://<your-host>/mcp
```

**Header.** Sign in on the setup page at `/` to get a token and send `Authorization: Bearer <token>` (or
`X-Outlook-Token: <token>`). A raw Microsoft Graph access token is accepted too and used as it is.

```sh
claude mcp add --transport http outlook https://<your-host>/mcp --header "Authorization: Bearer <token>"
```

## Tools

`GET /api/tools` lists them with their arguments. Each tool carries MCP annotations: reads are `readOnlyHint`, and
tools that send mail or delete are `destructiveHint`, so clients can ask before running them.

| Area     | Tools                                                                                                                            |
| -------- | -------------------------------------------------------------------------------------------------------------------------------- |
| Account  | `get_profile`, `list_contacts`                                                                                                   |
| Read     | `list_mail_folders`, `list_messages` (filters and full-text search), `get_message`, `read_attachment`                            |
| Draft    | `create_draft`, `create_reply_draft`, `create_forward_draft`, `update_draft`                                                     |
| Send     | `send_draft`, `send_message`                                                                                                     |
| Organize | `update_message` (read, flag, categories), `move_message`, `delete_message` (to Deleted Items)                                   |
| Calendar | `list_calendars`, `list_events`, `get_event`, `create_event`, `update_event`, `delete_event`, `respond_to_event`, `get_schedule` |

Reading never marks mail as read. Bodies come back as plain text (Outlook converts HTML) unless `format: html` is
asked for, and long ones are paged with `offset`. `read_attachment` returns text files as text, images as images,
attached emails as their text, and other files as an embedded resource. Lists are paged with an opaque
`next_cursor`, which the server only follows to the same kind of list. Every Graph request is under `/me`; ids are
encoded as single path segments, so no argument can reach another mailbox.

## Configuration

Everything is set in `wrangler.jsonc`: `vars` for production, and the same again under `previews.vars`, because a
Preview inherits nothing (a test checks the two match). Locally, put them in `.dev.vars`. `TOKEN_SECRET` is a secret,
not a var. None has a default in code: a missing or malformed one stops the Worker with a message naming it.

| Variable                    | In `wrangler.jsonc`                                                    | Meaning                                                                           |
| --------------------------- | ---------------------------------------------------------------------- | --------------------------------------------------------------------------------- |
| `TOKEN_SECRET`              | secret                                                                 | 32+ random characters (`openssl rand -hex 32`); seals every token. Keep it stable |
| `MICROSOFT_CLIENT_ID`       | `27922004-5251-4030-b22d-91ecd9a37ea4`                                 | the public OAuth client users sign in with (Outlook Mobile)                       |
| `MICROSOFT_CLIENT_NAME`     | `Outlook`                                                              | the app name Microsoft's consent screen shows; the setup page repeats it          |
| `MICROSOFT_AUTHORIZE_URL`   | `https://login.microsoftonline.com/common/oauth2/v2.0/authorize`       | authorization endpoint (https); pick the tenant here                              |
| `MICROSOFT_TOKEN_URL`       | `https://login.microsoftonline.com/common/oauth2/v2.0/token`           | token endpoint (https)                                                            |
| `MICROSOFT_DEVICE_CODE_URL` | `https://login.microsoftonline.com/common/oauth2/v2.0/devicecode`      | device code endpoint (https)                                                      |
| `MICROSOFT_REDIRECT_URI`    | `msauth://com.microsoft.office.outlook/fcg80qvoM1YMKJZibjBwQcDfOno%3D` | where Microsoft sends the browser; the address users paste back                   |
| `MICROSOFT_SCOPES`          | `offline_access` and the Graph permissions, space-separated            | what the sign-in asks for; `offline_access` is needed for a refresh token         |
| `LOG_LEVEL`                 | `info`                                                                 | `debug` also logs successful Graph and sign-in calls                              |

After changing `wrangler.jsonc`, run `pnpm types` to regenerate the Worker's `Env` type.

### Tokens

Everything the server issues is sealed with a key derived from `TOKEN_SECRET`, and the sealed payload holds the
Microsoft refresh token. Each request trades it for a Graph access token when a tool first needs one.

| Token               | Lifetime                                       |
| ------------------- | ---------------------------------------------- |
| setup-page token    | 90 days (Microsoft's refresh token lifetime)   |
| OAuth code          | 60 seconds                                     |
| OAuth access token  | 12 hours                                       |
| OAuth refresh token | 90 days, renewed at Microsoft on every refresh |

The server cannot revoke a single token (rotating `TOKEN_SECRET` signs everyone out). A user revokes access by
removing Outlook from their Microsoft account's apps, which makes every token they hold stop working.

### Logging

Logs are JSON lines, one per request, plus one per tool call. Each carries `ip` (Cloudflare's `CF-Connecting-IP`) and
`tokenId`, the first 12 hex characters of the SHA-256 of the credential. Graph calls are logged by method, path shape
(`/me/messages/{id}`) and status. Tokens, codes, ids, addresses, subjects, bodies and search terms are never logged;
the tests check this.

## Development

Needs Node 26.11 or newer (see `.node-version`) and [pnpm](https://pnpm.io) (`corepack enable` picks the right version).

```sh
pnpm install
echo "TOKEN_SECRET=$(openssl rand -hex 32)" > .dev.vars   # the MICROSOFT_* vars come from wrangler.jsonc
pnpm dev            # Worker on :8787 + Vite on :5173; open :5173
pnpm check          # ESLint, Prettier, typecheck, tests with 100% coverage (end-to-end tests included)
pnpm test:browser   # Playwright tests of the setup and OAuth pages
pnpm test:clients   # Claude Code, Codex and opencode against the Worker (needs those CLIs installed)
pnpm format         # fix what can be fixed
```

Code lives in `packages/`: `shared`, `server` (the Worker), `web` (the setup page) and `e2e`. The end-to-end tests run
the bundled Worker in workerd against a mock Microsoft (identity platform and Graph), so they need no network or
account. The client tests run the real CLIs, which need no login: a scripted model stands in for the provider
(`packages/e2e/src/clients`). The browser tests need Chromium: run `pnpm --filter @outlook-mcp/e2e exec playwright install chromium` once.
See [AGENTS.md](AGENTS.md) for conventions and how to add a tool.

## Deploy

```sh
pnpm exec wrangler login
pnpm exec wrangler secret put TOKEN_SECRET
pnpm run deploy
```

`wrangler.jsonc` routes the Worker to `outlookmcp.nasus.dev`; change or remove `routes` for your own. Alternatively,
`deploy.yml` tests and deploys every push to `main`; it needs the repository secrets `CLOUDFLARE_API_TOKEN`,
`CLOUDFLARE_ACCOUNT_ID` and `TOKEN_SECRET` (and `PREVIEW_TOKEN_SECRET` for pull request previews).
