import type { ToolBadge, ToolInfo } from '@mcp-commons/web/lib/tools.ts';

export { codeSegments, summary, toolArguments } from '@mcp-commons/web/lib/tools.ts';

/** What a tool may do, as a short label and the badge style for it. */
export function effectLabel(tool: Pick<ToolInfo, 'readOnly' | 'destructive'>): ToolBadge {
  if (tool.readOnly) return { text: 'read-only', style: '' };
  if (tool.destructive) return { text: 'sends or deletes', style: 'badge-danger' };
  return { text: 'writes', style: 'badge-write' };
}
