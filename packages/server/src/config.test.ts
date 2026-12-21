import { describe, expect, it } from 'vitest';

import { type Env, loadConfig } from './config.ts';

const SECRET = 's'.repeat(32);

const ENV: Env = {
  TOKEN_SECRET: SECRET,
  MICROSOFT_CLIENT_ID: 'client-1',
  MICROSOFT_CLIENT_NAME: 'Some App',
  MICROSOFT_AUTHORIZE_URL: 'https://login.example.com/authorize',
  MICROSOFT_TOKEN_URL: 'https://login.example.com/token',
  MICROSOFT_DEVICE_CODE_URL: 'https://login.example.com/devicecode',
  MICROSOFT_REDIRECT_URI: 'http://localhost',
  MICROSOFT_SCOPES: ' offline_access  Mail.Read\n',
};

describe('loadConfig', () => {
  it('reads every setting from the environment', () => {
    expect(loadConfig({ ...ENV, LOG_LEVEL: 'debug' })).toEqual({
      tokenSecret: SECRET,
      microsoft: {
        clientId: 'client-1',
        clientName: 'Some App',
        authorizeUrl: 'https://login.example.com/authorize',
        tokenUrl: 'https://login.example.com/token',
        deviceCodeUrl: 'https://login.example.com/devicecode',
        redirectUri: 'http://localhost',
        scopes: ['offline_access', 'Mail.Read'],
      },
      logLevel: 'debug',
    });
  });

  it('logs at info unless told otherwise', () => {
    expect(loadConfig(ENV).logLevel).toBe('info');
  });

  it.each([
    ['a missing secret', { TOKEN_SECRET: undefined }],
    ['a short secret', { TOKEN_SECRET: 'short' }],
    ['a missing client id', { MICROSOFT_CLIENT_ID: undefined }],
    ['a missing client name', { MICROSOFT_CLIENT_NAME: undefined }],
    ['a token endpoint over http', { MICROSOFT_TOKEN_URL: 'http://login.example.com/token' }],
    ['an authorize endpoint that is not a URL', { MICROSOFT_AUTHORIZE_URL: 'login' }],
    ['a missing device code endpoint', { MICROSOFT_DEVICE_CODE_URL: undefined }],
    ['a redirect that is not http(s)', { MICROSOFT_REDIRECT_URI: 'net.thunderbird://oauth2/callback' }],
    ['no scopes', { MICROSOFT_SCOPES: '  ' }],
    ['an unknown log level', { LOG_LEVEL: 'loud' }],
  ])('rejects %s', (_name, change) => {
    expect(() => loadConfig({ ...ENV, ...change })).toThrow(/Invalid configuration/);
  });
});
