<script lang="ts">
  import { llmsTxtUrl } from '../lib/constants';
  import { agentPrompt } from '../lib/snippets';
  import CopyButton from './CopyButton.svelte';

  const guide = llmsTxtUrl();
  const prompt = agentPrompt();
</script>

<section>
  <h3 class="mb-1 font-semibold">Let your agent set it up</h3>
  <p class="muted mb-3">
    The quickest way if your agent can add MCP servers itself. Copy this prompt and paste it into the agent.
    It links to the setup guide for agents, <a
      class="link"
      href={guide}
      target="_blank"
      rel="noopener noreferrer"
    >
      llms.txt
    </a>, and it never contains a token: you sign in to Microsoft through OAuth, or keep the token in a
    temporary file that the agent reads through a shell command.
  </p>
  <pre
    class="w-full overflow-x-auto rounded-lg bg-slate-100 p-3 text-xs whitespace-pre-wrap dark:bg-slate-800">{prompt}</pre>
  <div class="mt-3">
    <CopyButton text={prompt} label="Copy prompt" block />
  </div>
</section>
