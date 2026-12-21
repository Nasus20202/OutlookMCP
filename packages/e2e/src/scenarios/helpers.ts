import type { McpClient } from '../mcp.ts';
import { textOf } from '../mcp.ts';

/** Calls a tool that must succeed and returns its text. */
export async function text(
  client: McpClient,
  tool: string,
  args: Record<string, unknown> = {},
): Promise<string> {
  const result = await client.call(tool, args);
  if (result.isError) throw new Error(`${tool} reported an error: ${textOf(result)}`);
  return textOf(result);
}

/** Calls a tool that must succeed and parses its JSON text. */
export async function json<T = unknown>(
  client: McpClient,
  tool: string,
  args: Record<string, unknown> = {},
): Promise<T> {
  return JSON.parse(await text(client, tool, args)) as T;
}
