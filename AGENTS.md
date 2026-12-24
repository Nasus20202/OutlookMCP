# AGENTS.md

Stateless MCP server for Outlook (Microsoft Graph) on Cloudflare Workers, plus a Svelte setup page. See
[README.md](README.md) for what it does and how to run and deploy it. This file is what you need to change it safely.

## Layout

pnpm workspaces, TypeScript throughout (Node and pnpm versions are pinned in `.node-version` and `packageManager`).

- `packages/shared`: types and pure logic used by both sides (API bodies, header names, the Graph scopes, parsing the
  pasted sign-in address). Consumed as source, no build step.
- `packages/server`: the Worker. Entry `src/worker.ts`; Hono app in `app.ts`; MCP endpoint `mcp.ts`; `microsoft/`
  holds the identity client (`identity.ts`: device code, code + PKCE, refresh) and the Graph client (`graph.ts`);
  `tools/`; `oauth/` (sealing, delegating to `@mcp-commons/worker`) and `routes/` (`signin.ts` for the setup page,
  `oauth.ts` delegating OAuth 2.1 routes to `@mcp-commons/worker`).
- `packages/web`: Svelte 5 + Tailwind 4, built by Vite into `packages/web/dist` and served as static assets, sharing
  UI components and API helpers with `@mcp-commons/web`. Besides the setup page it holds the OAuth consent screen at
  `/connect` (`/oauth/authorize` redirects there; `/oauth/request` and `POST /oauth/authorize` are its JSON backend).
  `public/_headers` gives it a no-framing CSP.
- `packages/e2e`: end-to-end tests, built on `@mcp-commons/e2e` harnesses. They run the bundled Worker in workerd
  (Miniflare) with the outbound network replaced by a mock Microsoft (`src/mock/microsoft.ts`: identity platform and the
  Graph endpoints the tools use, one mailbox per user). `src/worker.ts` boots it, `src/world.ts` is the per-suite
  setup, `src/helpers.ts` signs a user in the way the page does. Browser tests (Playwright, `src/browser/*.spec.ts`,
  `pnpm test:browser`) drive the built setup page and the consent page against the same stack; Microsoft's own sign-in
  page is stubbed and the mock issues the code. Client tests (`src/clients/*.client.test.ts`, `pnpm test:clients`, a CI
  job per CLI) run the real Claude Code, Codex and opencode CLIs against the Worker using the shared harness in
  `@mcp-commons/e2e` (scripted model, CLI runners, and consent-page automation). Rows are `drivers.ts` entries; they
  are skipped when the CLI is not installed unless `E2E_REQUIRE_CLIENTS` is set. A new tool needs no change there; add
  a `CASES` row only to cover a new kind of result.
- Shared tooling config (`eslint.config.js`, `prettier.config.js`, `tsconfig.base.json`) extends `@mcp-commons/config`.
- `wrangler.jsonc`: `/mcp`, `/api/*`, `/oauth/*` and `/.well-known/*` run the Worker first; everything else is an asset.

## Commands

```sh
pnpm check     # ESLint + Prettier + typecheck + tests (100% coverage enforced): run before finishing any change
pnpm format    # eslint --fix and prettier --write
pnpm test:browser  # Playwright; not part of check
pnpm test:clients  # real coding-agent CLIs against the Worker; not part of check
pnpm types     # regenerate packages/server/worker-configuration.d.ts after editing wrangler.jsonc
               # (move .dev.vars away first: wrangler adds its secrets to the types, which CI does not have)
pnpm run deploy  # not `pnpm deploy`, which is a different built-in command
```

## Rules that matter

- **One mailbox, the caller's.** Every Graph request goes through `GraphClient`, which refuses paths outside `/me`.
  Put caller-supplied ids into paths only through `seg()` (encoded, no dot segments) and validate id arguments with
  `itemId()`. Paging cursors are followed only through `fetchPage`, which checks they lead to the same kind of list.
- **Public clients, no secret, configured in wrangler.** Two providers (`outlook`: Microsoft Office; `thunderbird`:
  Mozilla Thunderbird) each have `MICROSOFT_<PROVIDER>_*` vars in `wrangler.jsonc`, repeated under `previews.vars`, read
  by `config.ts` with no defaults in code; `MICROSOFT_DEFAULT_PROVIDER` picks the default. Do not hard-code them
  anywhere: the server gets `config.providers`, the page from `/api/config`. Change them in both blocks
  (`wrangler-vars.e2e.test.ts` checks they match), then run `pnpm types`. The refresh token is sealed with the provider
  that issued it and is only ever traded with that provider's client. Both clients redirect to an address nothing
  listens on, which is why the browser sign-in ends with the user pasting it. PKCE (S256) is always used, and the
  state is checked against the sealed handle. Other public clients checked are in `docs/microsoft-clients.md`.
- **Never log or return secrets.** Microsoft access and refresh tokens, codes, sealed values, device codes and the PKCE
  verifier must not appear in logs, errors or responses. Neither may personal data: addresses, names, subjects,
  bodies, search terms, ids. Graph calls are logged by method, `shapeOf(path)` (ids replaced) and status. Users are
  identified only by `ip` and `tokenId` (`http/client-info.ts`). Tests assert this in unit and e2e suites.
- **Writes are explicit.** Every tool declares its `effect` (`read`, `write`, `destructive`), which becomes its MCP
  annotations and the badge on the setup page. Sending mail and deleting are `destructive`; prefer drafts in
  descriptions. `delete_message` moves to Deleted Items, never deletes for good. Reading never marks mail as read.
- **Stateless.** No user-dependent module state, no storage bindings. A fresh MCP server is built per request.
  `oauth/sealer.ts` seals everything (AES-GCM, key from `TOKEN_SECRET`), with the kind authenticated so one sealed value
  cannot stand in for another. Redirect URIs of OAuth clients live inside the sealed client id and are matched exactly;
  never redirect to an unvalidated URI.
- **Call `fetch` as a plain function.** On Workers, `this.fetchImpl(...)` throws "Illegal invocation" (regression test
  in `microsoft/identity.test.ts`).
- **Types live in their own files** (`packages/shared/src/api.ts`, `packages/web/src/lib/types/`). API shapes are
  defined once in `shared` and used by server and web.

## Adding a tool

1. Add a name to `ToolName` (`tools/names.ts`).
2. Add a `defineTool({...})` entry in the file for its area (`tools/mail.ts`, `calendar.ts`, `profile.ts`): zod input,
   `effect`, and `run`, which returns a value to send as JSON or ready content blocks. Shape Graph's answer down to what
   a reader needs (`compact`, `person`, `summarize`), keeping every id another tool takes. Throw `ToolError` for
   arguments that cannot work together.
3. Unit test it next to the code with `setup` and `toolJson` from `app-test-utils.ts`, against `fakeMicrosoft`.
   Coverage must stay at 100%.
4. Add it to `COVERED` in `packages/e2e/src/tools.e2e.test.ts` (that suite fails otherwise), and teach the mock
   Microsoft the endpoint if a scenario uses it. The web page and `/api/tools` pick the tool up automatically.

Write the description for the model: say what the tool returns, when to prefer a sibling tool, which tool an id comes
from (`itemId('list_messages')` repeats it), and, for writes, that the user should have asked.

## Conventions

- Strict TypeScript with `erasableSyntaxOnly`: no enums, namespaces or constructor parameter properties; use `as const`
  objects with a matching type. Import local files with the `.ts` extension. Zod is imported as `zod/v4`.
- Interfaces, not type aliases, for object shapes (an ESLint rule).
- Style is enforced by ESLint (type-aware) and Prettier; run `pnpm format` instead of fixing it by hand. `no-console` is
  an error; the logger is the one place that may use the console.
- Keep Svelte components thin: logic goes in `packages/web/src/lib` (or `shared`) where it is unit tested.
- Tests sit next to the code (`*.test.ts`). Behaviour that crosses the HTTP boundary (the real Worker runtime, the
  sign-ins, OAuth) is tested in `packages/e2e`; keep the mock faithful to Microsoft (error shapes, PKCE checks,
  one-time codes, `ConsistencyLevel` for `$search`) rather than making it echo whatever the Worker sends.
- Commits follow [Conventional Commits](https://www.conventionalcommits.org): `type(scope): summary`, imperative,
  lowercase. One logical change per commit.

## Dependencies

- Pin exact versions; Renovate does the updates. Do not loosen ranges or hand-bump versions.
- Keep the `typescript` and `@typescript/native` aliases in the root `package.json` as they are: tools need the first,
  `tsc` comes from the second.
- A package that needs a build script must be approved in `allowBuilds` in `pnpm-workspace.yaml`.
