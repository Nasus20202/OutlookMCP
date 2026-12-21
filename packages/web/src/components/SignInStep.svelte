<script lang="ts">
  import type { DeviceStartResponse, Provider } from '@outlook-mcp/shared';
  import { onMount } from 'svelte';

  import { finishRedirectSignIn, pollDeviceSignIn, startDeviceSignIn, startRedirectSignIn } from '../lib/api';
  import { waitForDevice } from '../lib/device';
  import { chooseProvider, chosenProvider, loadConfig, session, signedIn } from '../lib/session.svelte';

  interface Props {
    /** Called once the user is signed in, with the token. */
    onDone?: (token: string) => void;
  }

  let { onDone }: Props = $props();

  type Tab = 'device' | 'browser';
  let tab = $state<Tab>('device');
  let error = $state('');
  let busy = $state(false);

  let device = $state<DeviceStartResponse>();
  /** Bumped to stop a device wait that is no longer wanted. */
  let attempt = 0;
  let notice = $state('');
  /** True for one poll interval after a manual check, so clicks cannot exceed Microsoft's rate limit. */
  let cooldown = $state(false);
  let cooldownTimer: ReturnType<typeof setTimeout> | undefined;

  let redirectHandle = $state('');
  let pasted = $state('');

  const message = (e: unknown) => (e instanceof Error ? e.message : String(e));

  const chosen = $derived(chosenProvider());
  const appName = $derived(chosen?.clientName ?? 'the app');
  const redirectUri = $derived(chosen?.redirectUri ?? '');
  const provider = $derived(session.provider ?? session.config?.defaultProvider ?? 'outlook');

  onMount(() => {
    loadConfig().catch((e: unknown) => (error = message(e)));
  });

  function finish(result: { token: string; account: { name: string; email: string } }) {
    signedIn(result);
    onDone?.(result.token);
  }

  async function startDevice() {
    error = '';
    notice = '';
    busy = true;
    const mine = ++attempt;
    try {
      device = await startDeviceSignIn(provider);
      const result = await waitForDevice({
        handle: device.handle,
        interval: device.interval,
        expiresIn: device.expiresIn,
        poll: pollDeviceSignIn,
        cancelled: () => mine !== attempt,
      });
      if (result) {
        finish(result);
        device = undefined;
      }
    } catch (e) {
      // Keep the code on screen so the user can retry with "Finish sign-in" (e.g. after a throttled check).
      if (mine === attempt) error = message(e);
    } finally {
      if (mine === attempt) busy = false;
    }
  }

  /**
   * Checks once whether the code has been approved, instead of waiting for the next automatic check. Stops the
   * automatic wait first, so a click never adds a poll on top of it.
   */
  async function finishDevice() {
    if (!device || cooldown) return;
    error = '';
    notice = '';
    busy = true;
    const mine = ++attempt;
    try {
      const outcome = await pollDeviceSignIn(device.handle);
      if (outcome.status === 'done') {
        finish(outcome);
        device = undefined;
      } else {
        notice = 'Not approved yet. Finish signing in at Microsoft, then press “Finish sign-in” again.';
        // One poll per interval, the same spacing Microsoft asks for automatic polls.
        cooldown = true;
        clearTimeout(cooldownTimer);
        cooldownTimer = setTimeout(() => (cooldown = false), Math.max(1, device.interval) * 1000);
      }
    } catch (e) {
      if (mine === attempt) error = message(e);
    } finally {
      if (mine === attempt) busy = false;
    }
  }

  async function startBrowser() {
    error = '';
    try {
      const started = await startRedirectSignIn(provider);
      redirectHandle = started.handle;
      window.open(started.authorizeUrl, '_blank', 'noopener');
    } catch (e) {
      error = message(e);
    }
  }

  async function finishBrowser(event: SubmitEvent) {
    event.preventDefault();
    error = '';
    busy = true;
    try {
      finish(await finishRedirectSignIn(redirectHandle, pasted));
      pasted = '';
      redirectHandle = '';
    } catch (e) {
      error = message(e);
    } finally {
      busy = false;
    }
  }

  function choose(next: Tab) {
    attempt++;
    clearTimeout(cooldownTimer);
    cooldown = false;
    busy = false;
    device = undefined;
    error = '';
    notice = '';
    tab = next;
  }

  function pick(id: Provider) {
    chooseProvider(id);
    attempt++;
    clearTimeout(cooldownTimer);
    cooldown = false;
    busy = false;
    device = undefined;
    redirectHandle = '';
    pasted = '';
    error = '';
    notice = '';
  }
</script>

<div class="space-y-4">
  {#if session.config && session.config.providers.length > 1}
    <fieldset>
      <legend class="eyebrow mb-2">Sign-in app</legend>
      <div class="space-y-2">
        {#each session.config.providers as option (option.id)}
          <label
            class="flex cursor-pointer items-start gap-3 rounded-xl border p-3 transition {provider ===
            option.id
              ? 'border-sky-500 bg-sky-50 dark:bg-sky-950/40'
              : 'border-slate-200 hover:border-slate-300 dark:border-slate-700'}"
          >
            <input
              type="radio"
              name="provider"
              class="mt-1 accent-sky-600"
              checked={provider === option.id}
              onchange={() => pick(option.id)}
            />
            <span>
              <span class="block font-medium">{option.label}</span>
              <span class="muted block text-sm">{option.note}</span>
            </span>
          </label>
        {/each}
      </div>
    </fieldset>
  {/if}

  <p class="muted">
    Sign in with your Microsoft account: work or school (Microsoft 365) or personal (Outlook.com, Hotmail).
    Microsoft will ask you to let <strong>{appName}</strong> read and write your mail and calendar: this server
    signs in with that app’s public registration.
  </p>

  <div class="tabs" role="tablist">
    <button
      role="tab"
      aria-selected={tab === 'device'}
      class="tab"
      class:tab-active={tab === 'device'}
      onclick={() => choose('device')}
    >
      Sign-in code
    </button>
    <button
      role="tab"
      aria-selected={tab === 'browser'}
      class="tab"
      class:tab-active={tab === 'browser'}
      onclick={() => choose('browser')}
    >
      Browser sign-in
    </button>
  </div>

  {#if tab === 'device'}
    {#if device}
      <ol class="muted list-decimal space-y-3 pl-5">
        <li>
          Open <a class="link" href={device.verificationUri} target="_blank" rel="noopener noreferrer">
            {device.verificationUri}
          </a>
          and enter this code:
          <div class="code-box mt-2 select-all" aria-label="Sign-in code">{device.userCode}</div>
        </li>
        <li>Sign in and allow access. This page notices by itself when you are done.</li>
      </ol>
      {#if busy}
        <p class="muted text-sm" aria-live="polite">Waiting for you to finish signing in…</p>
      {/if}
      <button class="btn btn-secondary" onclick={finishDevice} disabled={cooldown}> Finish sign-in </button>
      {#if notice}<p class="alert alert-note">{notice}</p>{/if}
    {:else}
      <p class="muted">
        You get a short code to enter at microsoft.com. Works on any device, even another phone or computer.
      </p>
      <button class="btn btn-primary" onclick={startDevice} disabled={busy}>Get a sign-in code</button>
    {/if}
  {:else}
    <ol class="muted list-decimal space-y-2 pl-5">
      <li>
        <button class="btn btn-primary" onclick={startBrowser}>Open Microsoft sign-in ↗</button>
      </li>
      <li>Sign in and allow access.</li>
      <li>
        Microsoft then sends you to an address starting with <code>{redirectUri}</code> and
        <code>?code=</code>, which may not load: that is expected. Copy the whole address from the address bar
        and paste it below.
      </li>
    </ol>
    <form class="space-y-3" onsubmit={finishBrowser}>
      <textarea
        rows="3"
        class="input"
        placeholder={`${redirectUri}?code=…`}
        spellcheck="false"
        aria-label="Address after sign-in"
        bind:value={pasted}></textarea>
      <button class="btn btn-primary" type="submit" disabled={busy || !redirectHandle || !pasted.trim()}>
        Finish sign-in
      </button>
    </form>
  {/if}

  {#if error}<p class="alert alert-error" role="alert">{error}</p>{/if}
  {#if session.account}
    <p class="alert alert-success">
      ✓ Signed in as {session.account.name}{session.account.email &&
      session.account.email !== session.account.name
        ? ` (${session.account.email})`
        : ''}.
    </p>
  {/if}
</div>
