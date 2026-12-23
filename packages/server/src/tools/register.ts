import { registerTools as sharedRegisterTools, type ToolErrors } from '@mcp-commons/worker';
import type { McpServer } from '@modelcontextprotocol/server';

import { GraphError, IdentityError, TransportError } from '../microsoft/errors.ts';
import type { ToolContext } from './define.ts';
import { Effect, ToolError } from './define.ts';
import { TOOLS } from './definitions.ts';

/** MCP annotations for a tool's effect. Everything reaches outside (the user's mailbox), and nothing is idempotent but reads. */
export function annotationsFor(effect: Effect) {
  return {
    readOnlyHint: effect === Effect.Read,
    destructiveHint: effect === Effect.Destructive,
    idempotentHint: effect === Effect.Read,
    openWorldHint: false,
  };
}

/** How the shared registry recognises Microsoft's errors, for the logs and for what the model is told. */
export const errors: ToolErrors = {
  kind: (error) => {
    if (error instanceof GraphError) return error.code;
    if (error instanceof IdentityError) return `signin_${error.code}`;
    if (error instanceof TransportError) return 'transport';
    if (error instanceof ToolError) return 'bad_arguments';
    return 'internal';
  },
  isReportable: (error): error is Error =>
    error instanceof GraphError ||
    error instanceof IdentityError ||
    error instanceof TransportError ||
    error instanceof ToolError,
};

/** Registers every tool on `server`; each call acts on behalf of the caller `context.graph` is bound to. */
export function registerTools(server: McpServer, context: ToolContext): void {
  // The shared registry only passes the context through; Outlook's carries `graph` rather than `client`.
  const shared = context as unknown as Parameters<typeof sharedRegisterTools>[1];
  // Outlook describes a tool by its effect (read/write/destructive); the registry wants the MCP kind.
  const definitions = TOOLS.map((tool) => ({
    ...tool,
    kind: {
      readOnly: tool.effect === Effect.Read,
      destructive: tool.effect === Effect.Destructive,
      idempotent: tool.effect === Effect.Read,
    },
  }));
  sharedRegisterTools<unknown>(
    server,
    shared,
    definitions as unknown as Parameters<typeof sharedRegisterTools>[2],
    errors,
    {
      annotationsFor: (tool) => annotationsFor((tool as unknown as { effect: Effect }).effect),
      logFields: (tool) => ({ effect: (tool as unknown as { effect: Effect }).effect }),
    },
  );
}
