<script lang="ts">
  import CopyButton from '@mcp-commons/web/components/CopyButton.svelte';
  import ExampleList from '@mcp-commons/web/components/ExampleList.svelte';
  import { MASK, mcpEndpoint } from '@mcp-commons/web/lib/constants.ts';
  import { headerExamples, oauthExamples } from '@mcp-commons/web/lib/snippets.ts';

  import { TOKEN_PLACEHOLDER } from '../lib/constants';
  import { chosenProvider, session } from '../lib/session.svelte';
  import { snippetConfig } from '../lib/snippets';
  import SignInStep from './SignInStep.svelte';

  const endpoint = mcpEndpoint();

  let reveal = $state(false);
  const hasToken = $derived(session.token !== '');
  const realToken = $derived(session.token || TOKEN_PLACEHOLDER);
  const shownToken = $derived(hasToken && !reveal ? MASK : realToken);
</script>

<p class="muted mb-4">
  Any agent or IDE that supports remote MCP servers (Streamable HTTP) will work. Add a server with the URL
  below, then authenticate in one of two ways.
</p>
<dl class="mb-5">
  <dt class="eyebrow mb-1">Server URL</dt>
  <dd class="flex items-center gap-2">
    <code class="value">{endpoint}</code>
    <CopyButton text={endpoint} />
  </dd>
</dl>

<div class="space-y-6">
  <section>
    <h3 class="mb-1 font-semibold">Option A: sign in with OAuth (recommended)</h3>
    <p class="muted">
      For any client that supports OAuth, such as Claude Code, Codex, opencode, ChatGPT or claude.ai
      connectors. Add the server URL only, with no header. When the client asks you to sign in, it opens a
      page on this server where you sign in to Microsoft. Your assistant then receives an encrypted access
      token, valid for 12 hours and renewed automatically.
    </p>
    <p class="muted mt-2">
      If the client offers a choice, pick <strong>automatic (dynamic) client registration</strong>, or leave
      the OAuth client ID and secret empty.
    </p>
    <details class="mt-3">
      <summary class="link cursor-pointer text-sm">Config examples</summary>
      <div class="mt-3"><ExampleList shown={oauthExamples(snippetConfig)} /></div>
    </details>
  </section>

  <section>
    <h3 class="mb-2 font-semibold">Option B: send a token as a header</h3>
    <p class="muted mb-3">
      For clients without OAuth. Sign in here to get a token, then send it with every request.
    </p>
    <SignInStep />
    <dl class="mt-4 space-y-3">
      <div>
        <dt class="eyebrow mb-1">Authorization header</dt>
        <dd class="flex items-center gap-2">
          <code class="value">Authorization: Bearer {shownToken}</code>
          {#if hasToken}
            <button type="button" class="btn btn-secondary" onclick={() => (reveal = !reveal)}>
              {reveal ? 'Hide' : 'Show'}
            </button>
          {/if}
          <CopyButton text={`Bearer ${realToken}`} label="Copy value" disabled={!hasToken} />
        </dd>
      </div>
    </dl>
    <details class="mt-3">
      <summary class="link cursor-pointer text-sm">Config examples</summary>
      <div class="mt-3">
        <ExampleList
          shown={headerExamples(snippetConfig, { credential: shownToken })}
          copy={headerExamples(snippetConfig, { credential: realToken })}
          copyDisabled={!hasToken}
        />
      </div>
    </details>
    <p class="alert alert-note mt-5">
      🔒 The token is encrypted by this server and carries your Microsoft sign-in: treat it like a password.
      It lasts up to 90 days. To revoke it, remove {chosenProvider()?.clientName ?? 'the app'}’s access in
      your Microsoft account (<em> Privacy → Apps and services </em>, or <em>My Apps</em> for work accounts), or
      sign out everywhere.
    </p>
  </section>
</div>
