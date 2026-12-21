import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { MicrosoftVars } from './worker.ts';

/** wrangler.jsonc, read the way wrangler does (JSON with comments and trailing commas). */
function wranglerConfig(): { vars: Record<string, string>; previews: { vars: Record<string, string> } } {
  const text = readFileSync(new URL('../../../wrangler.jsonc', import.meta.url), 'utf8')
    .replace(/^\s*\/\/.*$/gm, '')
    .replace(/,(\s*[}\]])/g, '$1');
  return JSON.parse(text) as ReturnType<typeof wranglerConfig>;
}

describe('wrangler.jsonc', () => {
  const config = wranglerConfig();

  it('gives previews the same vars as production (a Preview inherits nothing)', () => {
    expect(config.previews.vars).toEqual(config.vars);
  });

  it('offers Microsoft Office and Thunderbird, each with its own client and redirect', () => {
    expect(config.vars).toMatchObject({
      MICROSOFT_DEFAULT_PROVIDER: 'outlook',
      MICROSOFT_OUTLOOK_CLIENT_ID: 'd3590ed6-52b3-4102-aeff-aad2292ab01c',
      MICROSOFT_OUTLOOK_REDIRECT_URI: 'https://login.microsoftonline.com/common/oauth2/nativeclient',
      MICROSOFT_THUNDERBIRD_CLIENT_ID: '9e5f94bc-e8a4-4e73-b8be-63364c29d753',
      MICROSOFT_THUNDERBIRD_REDIRECT_URI: 'http://localhost',
    });
    for (const provider of ['OUTLOOK', 'THUNDERBIRD'])
      expect(config.vars[`MICROSOFT_${provider}_SCOPES`]?.split(' ')).toContain('offline_access');
  });

  it('is what the end-to-end Worker runs with, apart from the client ids', () => {
    const strip = (vars: Record<string, string>) =>
      Object.fromEntries(
        Object.entries(vars)
          .filter(([key]) => key.startsWith('MICROSOFT_'))
          .map(([key, value]) => [key, key.endsWith('_CLIENT_ID') ? 'id' : value]),
      );
    expect(strip(MicrosoftVars)).toEqual(strip(config.vars));
  });
});
