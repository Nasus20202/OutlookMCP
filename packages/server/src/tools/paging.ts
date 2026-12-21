import * as z from 'zod/v4';

import { GRAPH_BASE, type GraphClient, type Query } from '../microsoft/graph.ts';
import { ToolError } from './define.ts';

/** A list as Graph returns it: one page, and a link to the next one when there is more. */
export interface GraphPage<T> {
  value: T[];
  '@odata.nextLink'?: string;
}

export const limit = (fallback: number, max: number) =>
  z
    .number()
    .int()
    .min(1)
    .max(max)
    .default(fallback)
    .describe(`most items to return (default ${fallback}, max ${max})`);

export const cursor = z
  .string()
  .min(1)
  .max(4096)
  .optional()
  .describe('`next_cursor` from the previous call with the same arguments, to get the next page');

/**
 * The cursor to hand back for Graph's next page: its link without the Graph address in front, so it stays an
 * opaque string the model copies. Undefined on the last page.
 */
export function nextCursor(page: GraphPage<unknown>): string | undefined {
  const link = page['@odata.nextLink'];
  return link?.startsWith(GRAPH_BASE) ? link.slice(GRAPH_BASE.length) : undefined;
}

/**
 * Fetches a page: the first one from `path` and `query`, or the one a cursor names. A cursor is only followed
 * when its path is the kind of list the tool reads (`family`), so a crafted one cannot read something else.
 */
export async function fetchPage<T>(
  graph: GraphClient,
  family: RegExp,
  path: string,
  query: Query,
  cursorValue: string | undefined,
  prefer?: string[],
): Promise<GraphPage<T>> {
  if (cursorValue === undefined) return graph.get<GraphPage<T>>(path, query, prefer);
  const url = URL.parse(`${GRAPH_BASE}${cursorValue}`);
  const relative = url?.pathname.slice(new URL(GRAPH_BASE).pathname.length);
  if (url?.origin !== new URL(GRAPH_BASE).origin || !relative || !family.test(relative))
    throw new ToolError('That cursor does not belong to this list. Call again without it.');
  return graph.get<GraphPage<T>>(decodeURIComponent(relative), Object.fromEntries(url.searchParams), prefer);
}
