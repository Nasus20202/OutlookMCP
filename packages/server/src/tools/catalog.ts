import { toolCatalog as sharedCatalog, type ToolInfo } from '@mcp-commons/worker';

import { Effect } from './define.ts';
import { TOOLS } from './definitions.ts';

/** The tools as the web UI shows them; derived from the same definitions MCP clients see. */
export const toolCatalog = (): ToolInfo[] => {
  const definitions = TOOLS.map((tool) => ({
    ...tool,
    kind: {
      readOnly: tool.effect === Effect.Read,
      destructive: tool.effect === Effect.Destructive,
      idempotent: tool.effect === Effect.Read,
    },
  }));
  return sharedCatalog(definitions as unknown as Parameters<typeof sharedCatalog>[0]);
};
