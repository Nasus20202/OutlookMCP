import type { ConfigResponse, ToolInfo, ToolsResponse } from '@outlook-mcp/shared';
import { Hono } from 'hono';

import type { MicrosoftClient } from '../config.ts';
import { toolCatalog } from '../tools/catalog.ts';

const CACHE_SECONDS = 300;

/** The read-only JSON API behind the setup page. */
export function apiRoutes(deps: { microsoft: MicrosoftClient }): Hono {
  const config: ConfigResponse = {
    clientName: deps.microsoft.clientName,
    redirectUri: deps.microsoft.redirectUri,
  };
  // Built on first use: converting every tool schema costs CPU that /mcp requests never need.
  let catalog: ToolInfo[] | undefined;

  return new Hono()
    .get('/api/config', (c) => {
      c.header('Cache-Control', `public, max-age=${CACHE_SECONDS}`);
      return c.json(config);
    })
    .get('/api/tools', (c) => {
      c.header('Cache-Control', `public, max-age=${CACHE_SECONDS}`);
      return c.json<ToolsResponse>({ tools: (catalog ??= toolCatalog()) });
    });
}
