<script lang="ts">
  import type { Snippet } from 'svelte';

  import { REPO_URL } from '../lib/constants';
  import Logo from './Logo.svelte';

  let { children }: { children: Snippet } = $props();
</script>

<header class="bg-gradient-to-br from-sky-600 via-sky-700 to-teal-700 text-white">
  <div class="mx-auto flex max-w-7xl items-center justify-between gap-10 px-4 py-14 sm:px-6">
    <div>
      <h1 class="text-4xl font-bold tracking-tight sm:text-5xl">Outlook MCP</h1>
      <p class="mt-4 max-w-xl text-lg text-sky-100">
        Let your AI agent read your mail and calendar, find what matters, and draft replies and meetings for
        you to review. Stateless: nothing is stored on the server.
      </p>
    </div>
    <Logo class="hidden size-32 shrink-0 drop-shadow-2xl sm:block lg:size-40" />
  </div>
</header>

<main class="mx-auto -mt-6 max-w-7xl space-y-6 px-4 pb-20 sm:px-6">
  {@render children()}
  <footer class="pt-4 text-center text-xs text-slate-500">
    <a class="link" href={REPO_URL} target="_blank" rel="noopener noreferrer">Source on GitHub</a>
  </footer>
</main>
