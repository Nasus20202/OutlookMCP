import type * as z from 'zod/v4';

import type { Logger } from '../logger.ts';
import type { GraphClient } from '../microsoft/graph.ts';
import type { ToolName } from './names.ts';

/** One block of a tool result, as MCP clients receive it. */
export type ToolContent =
  | { type: 'text'; text: string }
  | { type: 'image'; data: string; mimeType: string }
  | { type: 'resource'; resource: { uri: string; mimeType?: string; blob: string } };

/** What a tool run may use: Microsoft Graph as the caller, and a logger already tagged with the caller. */
export interface ToolContext {
  graph: GraphClient;
  logger: Logger;
}

/** A problem with the arguments a tool was given, explained for the model. Safe to show. */
export class ToolError extends Error {
  override name = 'ToolError';
}

/** What a tool does to the mailbox, for clients that ask before running tools that change things. */
export const Effect = {
  /** Only reads. */
  Read: 'read',
  /** Creates or changes something the user can see and undo (a draft, a flag, an event). */
  Write: 'write',
  /** Cannot be taken back: sends mail or deletes. */
  Destructive: 'destructive',
} as const;
export type Effect = (typeof Effect)[keyof typeof Effect];

export interface ToolDefinition {
  readonly name: ToolName;
  readonly description: string;
  readonly input: z.ZodObject;
  readonly effect: Effect;
  /** Validates `rawInput` and runs the tool. Throws on invalid input or Graph errors. */
  execute(context: ToolContext, rawInput: unknown): Promise<ToolContent[]>;
}

interface ToolSpec<Schema extends z.ZodObject> {
  name: ToolName;
  description: string;
  input: Schema;
  effect: Effect;
  /** Returns a value to send as JSON, or ready content blocks. */
  run(context: ToolContext, input: z.output<Schema>): Promise<unknown>;
}

const BLOCK_TYPES: ReadonlySet<unknown> = new Set(['text', 'image', 'resource']);

/** Whether a tool returned ready content blocks rather than a value to send as JSON. */
const isContent = (value: unknown): value is ToolContent[] =>
  Array.isArray(value) &&
  value.length > 0 &&
  value.every(
    (v: unknown) => typeof v === 'object' && v !== null && BLOCK_TYPES.has((v as { type?: unknown }).type),
  );

export function defineTool<Schema extends z.ZodObject>(spec: ToolSpec<Schema>): ToolDefinition {
  return {
    name: spec.name,
    description: spec.description,
    input: spec.input,
    effect: spec.effect,
    async execute(context, rawInput) {
      const result = await spec.run(context, spec.input.parse(rawInput));
      return isContent(result) ? result : jsonContent(result);
    },
  };
}

/**
 * The most characters of JSON a tool returns. Clients cut a tool result at about 25,000 tokens (roughly 100,000
 * characters), and a cut they make leaves the model without a word about what is missing.
 */
export const MAX_RESULT_CHARS = 80_000;

/** A result longer than {@link MAX_RESULT_CHARS}, cut there, saying so and how to ask for less. */
export function limitResult(text: string): string {
  if (text.length <= MAX_RESULT_CHARS) return text;
  const wrap = (shown: number) =>
    JSON.stringify({
      truncated: true,
      total_chars: text.length,
      shown_chars: shown,
      note:
        'This result is longer than a client can usually take, so only its beginning is shown (`partial`, cut ' +
        'mid-way). Ask for less: a smaller `limit`, a narrower time range or search, or `max_chars`.',
      partial: text.slice(0, shown),
    });
  let shown = MAX_RESULT_CHARS - 500;
  let out = wrap(shown);
  while (out.length > MAX_RESULT_CHARS) {
    shown -= out.length - MAX_RESULT_CHARS + 100;
    out = wrap(shown);
  }
  return out;
}

export const jsonContent = (data: unknown): ToolContent[] => [
  { type: 'text', text: limitResult(JSON.stringify(data ?? { ok: true })) },
];
