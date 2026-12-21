# outlook-mcp

An [MCP](https://modelcontextprotocol.io) server for Outlook mail and calendar, running on Cloudflare Workers at
[outlookmcp.nasus.dev](https://outlookmcp.nasus.dev). It talks to Microsoft Graph as the signed-in user and works with
Microsoft 365 work or school accounts and personal Outlook.com accounts. It is stateless: every request carries an
encrypted token, and nothing is stored.

Users sign in with a **public Microsoft OAuth client**, and can pick between two on the setup page (or the
`MICROSOFT_DEFAULT_PROVIDER` var):

- **Outlook** (default): Microsoft's Office client (`d3590ed6-52b3-4102-aeff-aad2292ab01c`), redirecting to
  `https://login.microsoftonline.com/common/oauth2/nativeclient`. Preauthorized for mail, calendar and contacts
  write, allowed on tenants that require admin approval for third-party apps, and works with personal accounts.
- **Thunderbird**: Mozilla Thunderbird's client (`9e5f94bc-e8a4-4e73-b8be-63364c29d753`), redirecting to
  `http://localhost`. Full Graph scopes and personal accounts; some organisations block it.

No Azure app of your own is needed. Each client's id, endpoints, redirect address and scopes are `vars` in
`wrangler.jsonc` (`MICROSOFT_OUTLOOK_*`, `MICROSOFT_THUNDERBIRD_*`; see [Configuration](#configuration)); other
public clients checked, with their ids and redirect URIs, are in [docs/microsoft-clients.md](docs/microsoft-clients.md).
Both are public clients with no secret, and both redirect only to an address nothing listens on, so the server offers
two sign-ins that fit them:

- **Sign-in code** (device code flow): the page shows a short code to enter at microsoft.com/devicelogin and notices
  by itself when the user is done.
- **Browser sign-in** (authorization code with PKCE): the user signs in, Microsoft sends the browser to the client's
  redirect address with `?code=…` (which does not load), and the user pastes that address back.

Either way the server receives a Microsoft refresh token, seals it with the provider that issued it (AES-256-GCM)
into its own token, and forgets it. Microsoft's consent screen names the chosen app ("Microsoft Office" or "Mozilla
Thunderbird"). If an organisation restricts even these apps, point the `MICROSOFT_*` vars at an app registration of
your own (a public client with your redirect URI and device code flow enabled).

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

| Variable                                                 | In `wrangler.jsonc`                                            | Meaning                                                                               |
| -------------------------------------------------------- | -------------------------------------------------------------- | ------------------------------------------------------------------------------------- |
| `TOKEN_SECRET`                                           | secret                                                         | 32+ random characters (`openssl rand -hex 32`); seals every token. Keep it stable     |
| `MICROSOFT_DEFAULT_PROVIDER`                             | `outlook`                                                      | `outlook` or `thunderbird`: the provider the setup page starts on                     |
| `MICROSOFT_OUTLOOK_CLIENT_ID`                            | `d3590ed6-52b3-4102-aeff-aad2292ab01c`                         | Outlook provider: Microsoft Office client                                             |
| `MICROSOFT_OUTLOOK_REDIRECT_URI`                         | `https://login.microsoftonline.com/common/oauth2/nativeclient` | Outlook provider: where Microsoft sends the browser; the address users paste back     |
| `MICROSOFT_OUTLOOK_SCOPES`                               | `offline_access` and the Graph permissions, space-separated    | Outlook provider: what the sign-in asks for; `offline_access` yields a refresh token  |
| `MICROSOFT_THUNDERBIRD_CLIENT_ID`                        | `9e5f94bc-e8a4-4e73-b8be-63364c29d753`                         | Thunderbird provider: Mozilla Thunderbird client                                      |
| `MICROSOFT_THUNDERBIRD_REDIRECT_URI`                     | `http://localhost`                                             | Thunderbird provider: where Microsoft sends the browser; the address users paste back |
| `MICROSOFT_THUNDERBIRD_SCOPES`                           | `offline_access` and the Graph permissions, space-separated    | Thunderbird provider: what the sign-in asks for                                       |
| `MICROSOFT_<PROVIDER>_{AUTHORIZE,TOKEN,DEVICE_CODE}_URL` | `https://login.microsoftonline.com/common/oauth2/v2.0/…`       | endpoints of each provider (https); pick the tenant here                              |
| `LOG_LEVEL`                                              | `info`                                                         | `debug` also logs successful Graph and sign-in calls                                  |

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
removing the app they signed in with (Microsoft Office or Mozilla Thunderbird) from their Microsoft account's apps,
which makes every token they hold stop working.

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
