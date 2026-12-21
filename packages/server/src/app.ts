import type { Provider } from '@outlook-mcp/shared';
import { Hono } from 'hono';

import type { AppConfig, ProviderConfig } from './config.ts';
import { clientInfo } from './http/client-info.ts';
import type { AppEnv } from './http/context.ts';
import { errorHandler, jsonError } from './http/errors.ts';
import { requestLogger } from './http/request-logger.ts';
import { type Logger, silentLogger } from './logger.ts';
import { createMcpEndpoint } from './mcp.ts';
import { MicrosoftIdentity } from './microsoft/identity.ts';
import { Sealer } from './oauth/sealer.ts';
import { apiRoutes } from './routes/api.ts';
import { mcpRoutes } from './routes/mcp.ts';
import { oauthRoutes } from './routes/oauth.ts';
import { signInRoutes } from './routes/signin.ts';

export interface AppDeps {
  /** Outbound HTTP; replaced in tests. */
  fetch?: typeof fetch;
  logger?: Logger;
}

/** Builds the HTTP app: the MCP endpoint at /mcp, the setup page's API under /api, and OAuth for MCP clients. */
export function createApp(config: AppConfig, deps: AppDeps = {}): Hono<AppEnv> {
  const logger = deps.logger ?? silentLogger;
  const fetchImpl = deps.fetch ?? fetch.bind(globalThis);
  const sealer = new Sealer(config.tokenSecret);
  const clients = new Map(config.providers.map((client) => [client.id, client]));
  const clientFor = (provider: Provider): ProviderConfig => {
    const client = clients.get(provider);
    if (!client) throw new Error(`No sign-in configured for ${provider}`);
    return client;
  };
  const identities = new Map<Provider, MicrosoftIdentity>();
  const identityFor = (provider: Provider): MicrosoftIdentity => {
    let identity = identities.get(provider);
    if (!identity) {
      identity = new MicrosoftIdentity({ fetch: fetchImpl, logger, client: clientFor(provider) });
      identities.set(provider, identity);
    }
    return identity;
  };

  return new Hono<AppEnv>()
    .use(clientInfo())
    .use(requestLogger(logger))
    .route(
      '/',
      mcpRoutes({
        endpoint: createMcpEndpoint({ fetch: fetchImpl, logger, identityFor }),
        logger,
        sealer,
      }),
    )
    .route('/', apiRoutes({ providers: config.providers, defaultProvider: config.defaultProvider }))
    .route(
      '/',
      signInRoutes({
        sealer,
        identityFor,
        redirectUriFor: (provider) => clientFor(provider).redirectUri,
        providers: config.providers.map((p) => p.id),
        defaultProvider: config.defaultProvider,
        fetch: fetchImpl,
        logger,
      }),
    )
    .route('/', oauthRoutes({ sealer, identityFor, logger }))
    .notFound((c) => c.json(jsonError('Not found'), 404))
    .onError(errorHandler(logger));
}
