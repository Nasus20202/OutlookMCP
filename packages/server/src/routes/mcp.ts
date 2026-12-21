import { Hono } from 'hono';

import { authenticate } from '../http/auth.ts';
import { mcpClientFrom } from '../http/client-info.ts';
import type { AppEnv } from '../http/context.ts';
import type { Logger } from '../logger.ts';
import type { McpEndpoint } from '../mcp.ts';
import type { Sealer } from '../oauth/sealer.ts';
import { OAUTH_PATHS } from './oauth.ts';

/** The MCP endpoint, behind authentication. */
export function mcpRoutes(deps: { endpoint: McpEndpoint; logger: Logger; sealer: Sealer }): Hono<AppEnv> {
  const { endpoint, logger, sealer } = deps;
  return new Hono<AppEnv>().all('/mcp', async (c) => {
    const caller = await authenticate(c.req.raw.headers, {
      sealer,
      resourceMetadataUrl: `${new URL(c.req.url).origin}${OAUTH_PATHS.resourceMetadata}/mcp`,
    });
    if (c.req.method === 'POST') {
      const mcpClient = await c.req.raw
        .clone()
        .json()
        .then(mcpClientFrom, () => undefined);
      if (mcpClient) logger.info('mcp client initialized', { ...c.get('client'), ...mcpClient });
    }
    return endpoint.handle(c.req.raw, caller, { ...c.get('client') });
  });
}
