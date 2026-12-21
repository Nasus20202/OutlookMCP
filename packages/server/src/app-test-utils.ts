import { type ErrorResponse, Provider } from '@outlook-mcp/shared';

import { createApp } from './app.ts';
import { createLogger } from './logger.ts';
import { Sealer } from './oauth/sealer.ts';
import { Lifetime, SealKind } from './oauth/types.ts';
import { fakeMicrosoft, MS_REFRESH, type Responder, TEST_SECRET, testConfig } from './test-utils.ts';

/** Helpers for tests that drive the whole app: its MCP endpoint over HTTP, against a fake Microsoft. */

export const MCP_HEADERS = {
  'Content-Type': 'application/json',
  Accept: 'application/json, text/event-stream',
};

export interface ToolResult {
  content?: { text?: string; type?: string; data?: string; mimeType?: string; resource?: { blob: string } }[];
  isError?: boolean;
}

export interface RpcResponse {
  result?: ToolResult & {
    tools?: { name: string; annotations?: { readOnlyHint?: boolean; destructiveHint?: boolean } }[];
  };
  error?: { message: string };
}

/** The token the setup page would hand out for `refresh`, sealed with the test secret. */
export const credentialFor = (refresh = MS_REFRESH, provider: Provider = Provider.Outlook): Promise<string> =>
  new Sealer(TEST_SECRET).seal(SealKind.Credential, { refreshToken: refresh, provider }, Lifetime.Credential);

/** The app wired to a fake Microsoft whose Graph answers with `graph`, collecting its log lines. */
export function setup(graph?: Responder, login?: Responder, config = testConfig()) {
  const microsoft = fakeMicrosoft(graph, login);
  const logs: string[] = [];
  const logger = createLogger('debug', (_l, line) => logs.push(line));
  const app = createApp(config, { fetch: microsoft.fetch, logger });
  return { app, microsoft, logs };
}

export type App = ReturnType<typeof createApp>;

export interface RpcReply {
  status: number;
  headers: Headers;
  /** The JSON-RPC message, or the JSON error body for HTTP-level failures. */
  body: RpcResponse & Partial<ErrorResponse>;
}

/** The MCP endpoint answers either plain JSON or a single SSE `data:` event; read it fully either way. */
export async function readReply(res: Response): Promise<RpcReply> {
  const text = await res.text();
  const data = text.split('\n').find((line) => line.startsWith('data: '));
  return {
    status: res.status,
    headers: res.headers,
    body: JSON.parse(data ? data.slice(6) : text || '{}') as RpcReply['body'],
  };
}

export async function rpc(
  app: App,
  method: string,
  params?: unknown,
  headers: Record<string, string> = {},
): Promise<RpcReply> {
  const res = await app.request('/mcp', {
    method: 'POST',
    headers: { ...MCP_HEADERS, Authorization: `Bearer ${await credentialFor()}`, ...headers },
    body: JSON.stringify({ jsonrpc: '2.0', id: 1, method, params }),
  });
  return readReply(res);
}

export const callTool = (app: App, name: string, args: unknown = {}, headers = {}) =>
  rpc(app, 'tools/call', { name, arguments: args }, headers);

/** Calls a tool that must succeed and parses its JSON text. */
export async function toolJson<T = Record<string, unknown>>(
  app: App,
  name: string,
  args: unknown = {},
): Promise<T> {
  const { body } = await callTool(app, name, args);
  if (!body.result || body.result.isError) throw new Error(`${name} failed: ${JSON.stringify(body)}`);
  return JSON.parse(body.result.content?.[0]?.text ?? 'null') as T;
}

/** The error text of a tool call that must fail. */
export async function toolError(app: App, name: string, args: unknown = {}): Promise<string> {
  const { body } = await callTool(app, name, args);
  if (!body.result?.isError) throw new Error(`${name} did not fail: ${JSON.stringify(body)}`);
  return body.result.content?.[0]?.text ?? '';
}
