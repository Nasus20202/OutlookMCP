<script lang="ts">
  import AgentSetup from '../components/AgentSetup.svelte';
  import ConnectStep from '../components/ConnectStep.svelte';
  import PageLayout from '../components/PageLayout.svelte';
  import Step from '../components/Step.svelte';
  import ToolList from '../components/ToolList.svelte';
</script>

<PageLayout>
  <Step n={1} title="Add it to your agent">
    <AgentSetup />
    <div class="my-8 flex items-center gap-3 text-xs tracking-wide text-slate-500 uppercase">
      <span class="h-px flex-1 bg-slate-200 dark:bg-slate-700"></span>
      or add it by hand
      <span class="h-px flex-1 bg-slate-200 dark:bg-slate-700"></span>
    </div>
    <ConnectStep />
  </Step>
  <Step n={2} title="What your agent can do"><ToolList /></Step>
</PageLayout>
