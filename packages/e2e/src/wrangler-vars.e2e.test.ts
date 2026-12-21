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

  it('signs in with Microsoft’s Outlook Mobile client, redirecting to its msauth scheme', () => {
    expect(config.vars).toMatchObject({
      MICROSOFT_CLIENT_ID: '27922004-5251-4030-b22d-91ecd9a37ea4',
      MICROSOFT_CLIENT_NAME: 'Outlook',
      MICROSOFT_REDIRECT_URI: 'msauth://com.microsoft.office.outlook/fcg80qvoM1YMKJZibjBwQcDfOno%3D',
    });
    expect(config.vars.MICROSOFT_SCOPES?.split(' ')).toContain('offline_access');
  });

  it('is what the end-to-end Worker runs with, apart from the client id', () => {
    expect({ ...MicrosoftVars, MICROSOFT_CLIENT_ID: config.vars.MICROSOFT_CLIENT_ID }).toEqual(
      Object.fromEntries(Object.entries(config.vars).filter(([key]) => key.startsWith('MICROSOFT_'))),
    );
  });
});
