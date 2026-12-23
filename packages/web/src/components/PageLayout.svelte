<script lang="ts">
  import Shared from '@mcp-commons/web/components/PageLayout.svelte';
  import type { Snippet } from 'svelte';

  import { REPO_URL } from '../lib/constants';
  import Logo from './Logo.svelte';

  let { children }: { children: Snippet } = $props();
</script>

<Shared
  title="Outlook MCP"
  tagline="Let your AI agent read your mail and calendar, find what matters, and draft replies and meetings for you to review. Stateless: nothing is stored on the server."
  repoUrl={REPO_URL}
  gradient="bg-gradient-to-br from-sky-600 via-sky-700 to-teal-700"
>
  {#snippet logo()}
    <Logo class="hidden size-32 shrink-0 drop-shadow-2xl sm:block lg:size-40" />
  {/snippet}
  {@render children()}
</Shared>
