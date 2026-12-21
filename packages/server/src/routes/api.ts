import type { ConfigResponse, Provider, ToolInfo, ToolsResponse } from '@outlook-mcp/shared';
import { Hono } from 'hono';

import type { ProviderConfig } from '../config.ts';
import { toolCatalog } from '../tools/catalog.ts';

const CACHE_SECONDS = 300;

/** The read-only JSON API behind the setup page. */
export function apiRoutes(deps: { providers: readonly ProviderConfig[]; defaultProvider: Provider }): Hono {
  const config: ConfigResponse = {
    providers: deps.providers.map((p) => ({
      id: p.id,
      label: p.label,
      clientName: p.clientName,
      note: p.note,
      redirectUri: p.redirectUri,
    })),
    defaultProvider: deps.defaultProvider,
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
