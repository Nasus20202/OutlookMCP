import { describe, expect, it } from 'vitest';

import { type Env, loadConfig } from './config.ts';

const SECRET = 's'.repeat(32);

const client = (prefix: string) => ({
  [`MICROSOFT_${prefix}_CLIENT_ID`]: `${prefix.toLowerCase()}-client`,
  [`MICROSOFT_${prefix}_AUTHORIZE_URL`]: `https://login.example.com/${prefix}/authorize`,
  [`MICROSOFT_${prefix}_TOKEN_URL`]: `https://login.example.com/${prefix}/token`,
  [`MICROSOFT_${prefix}_DEVICE_CODE_URL`]: `https://login.example.com/${prefix}/devicecode`,
  [`MICROSOFT_${prefix}_REDIRECT_URI`]: 'http://localhost',
  [`MICROSOFT_${prefix}_SCOPES`]: ' offline_access  Mail.Read\n',
});

const ENV = {
  TOKEN_SECRET: SECRET,
  ...client('OUTLOOK'),
  ...client('THUNDERBIRD'),
} as unknown as Env;

describe('loadConfig', () => {
  it('reads every provider from the environment', () => {
    expect(loadConfig({ ...ENV, LOG_LEVEL: 'debug' })).toEqual({
      tokenSecret: SECRET,
      providers: [
        {
          id: 'outlook',
          label: 'Outlook',
          clientName: 'Microsoft Office',
          note: expect.stringMatching(/Office/) as unknown,
          clientId: 'outlook-client',
          authorizeUrl: 'https://login.example.com/OUTLOOK/authorize',
          tokenUrl: 'https://login.example.com/OUTLOOK/token',
          deviceCodeUrl: 'https://login.example.com/OUTLOOK/devicecode',
          redirectUri: 'http://localhost',
          scopes: ['offline_access', 'Mail.Read'],
        },
        {
          id: 'thunderbird',
          label: 'Thunderbird',
          clientName: 'Mozilla Thunderbird',
          note: expect.stringMatching(/Thunderbird/) as unknown,
          clientId: 'thunderbird-client',
          authorizeUrl: 'https://login.example.com/THUNDERBIRD/authorize',
          tokenUrl: 'https://login.example.com/THUNDERBIRD/token',
          deviceCodeUrl: 'https://login.example.com/THUNDERBIRD/devicecode',
          redirectUri: 'http://localhost',
          scopes: ['offline_access', 'Mail.Read'],
        },
      ],
      defaultProvider: 'outlook',
      logLevel: 'debug',
    });
  });

  it('logs at info and defaults to Outlook unless told otherwise', () => {
    expect(loadConfig(ENV)).toMatchObject({ logLevel: 'info', defaultProvider: 'outlook' });
    expect(loadConfig({ ...ENV, MICROSOFT_DEFAULT_PROVIDER: 'thunderbird' }).defaultProvider).toBe(
      'thunderbird',
    );
  });

  it.each([
    ['a missing secret', { TOKEN_SECRET: undefined }],
    ['a short secret', { TOKEN_SECRET: 'short' }],
    ['a missing Outlook client id', { MICROSOFT_OUTLOOK_CLIENT_ID: undefined }],
    ['a missing Thunderbird client id', { MICROSOFT_THUNDERBIRD_CLIENT_ID: undefined }],
    ['a token endpoint over http', { MICROSOFT_OUTLOOK_TOKEN_URL: 'http://login.example.com/token' }],
    ['an authorize endpoint that is not a URL', { MICROSOFT_THUNDERBIRD_AUTHORIZE_URL: 'login' }],
    ['a missing device code endpoint', { MICROSOFT_OUTLOOK_DEVICE_CODE_URL: undefined }],
    ['a redirect that is not a URL', { MICROSOFT_THUNDERBIRD_REDIRECT_URI: 'not a url' }],
    ['no scopes', { MICROSOFT_OUTLOOK_SCOPES: '  ' }],
    ['an unknown default provider', { MICROSOFT_DEFAULT_PROVIDER: 'gmail' }],
    ['an unknown log level', { LOG_LEVEL: 'loud' }],
  ])('rejects %s', (_name, change) => {
    expect(() => loadConfig({ ...ENV, ...change })).toThrow(/Invalid configuration/);
  });
});
