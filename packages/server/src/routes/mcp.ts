import { type AppEnv, mcpClientFrom, mcpMethodsFrom } from '@mcp-commons/worker';
import { Hono } from 'hono';

import { authenticate } from '../http/auth.ts';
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
      const body = await c.req.raw
        .clone()
        .json()
        .catch(() => undefined);
      const methods = mcpMethodsFrom(body);
      if (methods.length > 0) {
        logger.debug(`[mcp] ${methods.join(', ')}`, { ...c.get('client'), methods });
      }
      const mcpClient = mcpClientFrom(body);
      if (mcpClient) logger.info('[mcp] client initialized', { ...c.get('client'), ...mcpClient });
    }
    return endpoint.handle(c.req.raw, caller, { ...c.get('client') });
  });
}
