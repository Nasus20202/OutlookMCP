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

  it('signs in with Microsoft’s Graph Command Line Tools client, redirecting to localhost', () => {
    expect(config.vars).toMatchObject({
      MICROSOFT_CLIENT_ID: '14d82eec-204b-4c2f-b7e8-296a70dab67e',
      MICROSOFT_CLIENT_NAME: 'Microsoft Graph Command Line Tools',
      MICROSOFT_REDIRECT_URI: 'http://localhost',
    });
    expect(config.vars.MICROSOFT_SCOPES?.split(' ')).toContain('offline_access');
  });

  it('is what the end-to-end Worker runs with, apart from the client id', () => {
    expect({ ...MicrosoftVars, MICROSOFT_CLIENT_ID: config.vars.MICROSOFT_CLIENT_ID }).toEqual(
      Object.fromEntries(Object.entries(config.vars).filter(([key]) => key.startsWith('MICROSOFT_'))),
    );
  });
});
