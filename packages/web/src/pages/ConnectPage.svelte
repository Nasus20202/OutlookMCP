<script lang="ts">
  import type { AuthorizeContextResponse } from '@outlook-mcp/shared';
  import { onMount } from 'svelte';

  import PageLayout from '../components/PageLayout.svelte';
  import SignInStep from '../components/SignInStep.svelte';
  import { fetchAuthorizeContext, submitConsent } from '../lib/api';
  import { requestFields } from '../lib/consent';
  import { onLinkClick } from '../lib/router.svelte';
  import { session } from '../lib/session.svelte';

  const query = window.location.search;

  let context = $state<AuthorizeContextResponse>();
  let loadError = $state('');
  let error = $state('');
  let busy = $state(false);

  onMount(() => {
    const robots = document.createElement('meta');
    robots.name = 'robots';
    robots.content = 'noindex';
    document.head.append(robots);
    fetchAuthorizeContext(query).then(
      (loaded) => (context = loaded),
      (e: unknown) => {
        loadError = e instanceof Error ? e.message : 'Invalid authorization request.';
      },
    );
    return () => robots.remove();
  });

  async function allow() {
    busy = true;
    error = '';
    try {
      window.location.assign(await submitConsent({ ...requestFields(query), token: session.token }));
    } catch (e) {
      error = e instanceof Error ? e.message : 'Something went wrong.';
      busy = false;
    }
  }
</script>

<PageLayout>
  <section class="card mx-auto max-w-2xl">
    {#if loadError}
      <h2 class="text-xl font-semibold tracking-tight">Cannot connect</h2>
      <p class="alert alert-error" role="alert">{loadError}</p>
      <a class="link mt-4 inline-block" href="/" onclick={onLinkClick}>Back to setup</a>
    {:else if !context}
      <div class="skeleton" aria-busy="true"></div>
    {:else}
      <h2 class="text-xl font-semibold tracking-tight">Connect your Outlook account</h2>
      <p class="muted mt-1">
        <code>{context.redirectHost}</code> wants to use your Outlook mail and calendar through this server: read
        them, and write drafts, events and emails when you ask it to.
      </p>
      <div class="mt-5"><SignInStep /></div>
      {#if error}<p class="alert alert-error" role="alert">{error}</p>{/if}
      <button class="btn btn-primary mt-5 w-full py-2" onclick={allow} disabled={busy || !session.token}>
        Allow access
      </button>
      <p class="alert alert-note">
        🔒 Your Microsoft sign-in is sealed into an encrypted access token for your assistant. This server
        stores nothing.
      </p>
    {/if}
  </section>
</PageLayout>
