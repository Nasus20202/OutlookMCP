import type { ConfigResponse, ToolInfo, ToolsResponse } from '@outlook-mcp/shared';
import { Hono } from 'hono';

import { toolCatalog } from '../tools/catalog.ts';

const CACHE_SECONDS = 300;

/** The read-only JSON API behind the setup page. */
export function apiRoutes(deps: { tenant: string }): Hono {
  // Built on first use: converting every tool schema costs CPU that /mcp requests never need.
  let catalog: ToolInfo[] | undefined;

  return new Hono()
    .get('/api/config', (c) => {
      c.header('Cache-Control', `public, max-age=${CACHE_SECONDS}`);
      return c.json<ConfigResponse>({ tenant: deps.tenant });
    })
    .get('/api/tools', (c) => {
      c.header('Cache-Control', `public, max-age=${CACHE_SECONDS}`);
      return c.json<ToolsResponse>({ tools: (catalog ??= toolCatalog()) });
    });
}
