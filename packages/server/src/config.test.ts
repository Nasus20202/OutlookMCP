import { THUNDERBIRD_CLIENT_ID } from '@outlook-mcp/shared';
import { describe, expect, it } from 'vitest';

import { loadConfig } from './config.ts';

const SECRET = 's'.repeat(32);

describe('loadConfig', () => {
  it('applies defaults', () => {
    expect(loadConfig({ TOKEN_SECRET: SECRET })).toEqual({
      tokenSecret: SECRET,
      tenant: 'common',
      clientId: THUNDERBIRD_CLIENT_ID,
      logLevel: 'info',
    });
  });

  it('reads every setting', () => {
    expect(
      loadConfig({
        TOKEN_SECRET: SECRET,
        MICROSOFT_TENANT: 'contoso.onmicrosoft.com',
        MICROSOFT_CLIENT_ID: 'my-app',
        LOG_LEVEL: 'debug',
      }),
    ).toEqual({
      tokenSecret: SECRET,
      tenant: 'contoso.onmicrosoft.com',
      clientId: 'my-app',
      logLevel: 'debug',
    });
  });

  it.each([
    ['a missing secret', {}],
    ['a short secret', { TOKEN_SECRET: 'short' }],
    ['a tenant that could change the URL', { TOKEN_SECRET: SECRET, MICROSOFT_TENANT: 'x/../y' }],
    ['an unknown log level', { TOKEN_SECRET: SECRET, LOG_LEVEL: 'loud' }],
  ])('rejects %s', (_name, env) => {
    expect(() => loadConfig(env)).toThrow(/Invalid configuration/);
  });
});
