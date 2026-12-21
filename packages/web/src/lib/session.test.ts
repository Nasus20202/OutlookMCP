import type { ConfigResponse } from '@outlook-mcp/shared';
import { afterEach, describe, expect, it, vi } from 'vitest';

const config: ConfigResponse = {
  providers: [
    { id: 'outlook', label: 'Outlook', clientName: 'App', note: 'a', redirectUri: 'http://localhost' },
    {
      id: 'thunderbird',
      label: 'Thunderbird',
      clientName: 'Other',
      note: 'b',
      redirectUri: 'http://localhost:1',
    },
  ],
  defaultProvider: 'outlook',
};

vi.mock('./api', () => ({ fetchConfig: vi.fn(() => Promise.resolve(config)) }));

const { fetchConfig } = await import('./api');
const { chosenProvider, chooseProvider, loadConfig, session, signedIn } = await import('./session.svelte');

afterEach(() => vi.clearAllMocks());

describe('session', () => {
  it('keeps a sign-in', () => {
    signedIn({ token: 't', account: { name: 'Ann', email: 'a@x' } });
    expect(session).toMatchObject({ token: 't', account: { name: 'Ann' } });
  });

  it('loads the config once and picks the default provider', async () => {
    await loadConfig();
    await loadConfig();
    expect(session.config).toEqual(config);
    expect(session.provider).toBe('outlook');
    expect(chosenProvider()).toMatchObject({ id: 'outlook', clientName: 'App' });
    expect(fetchConfig).toHaveBeenCalledTimes(1);
  });

  it('falls back to the default when no provider is picked yet', () => {
    session.config = config;
    session.provider = undefined;
    expect(chosenProvider()).toMatchObject({ id: 'outlook' });
  });

  it('chooses another provider and forgets the sign-in made with the old one', () => {
    chooseProvider('outlook');
    signedIn({ token: 't', account: { name: 'Ann', email: 'a@x' } });
    chooseProvider('outlook');
    expect(session.token).toBe('t');
    chooseProvider('thunderbird');
    expect(session).toMatchObject({ provider: 'thunderbird', token: '' });
    expect(session.account).toBeUndefined();
    expect(chosenProvider()).toMatchObject({ id: 'thunderbird', clientName: 'Other' });
  });
});
