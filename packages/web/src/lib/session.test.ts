import { afterEach, describe, expect, it, vi } from 'vitest';

vi.mock('./api', () => ({
  fetchConfig: vi.fn(() => Promise.resolve({ clientName: 'App', redirectUri: 'x' })),
}));

const { fetchConfig } = await import('./api');
const { loadConfig, session, signedIn } = await import('./session.svelte');

afterEach(() => vi.clearAllMocks());

describe('session', () => {
  it('keeps a sign-in', () => {
    signedIn({ token: 't', account: { name: 'Ann', email: 'a@x' } });
    expect(session).toMatchObject({ token: 't', account: { name: 'Ann' } });
  });

  it('loads the config once', async () => {
    await loadConfig();
    await loadConfig();
    expect(session.config).toEqual({ clientName: 'App', redirectUri: 'x' });
    expect(fetchConfig).toHaveBeenCalledTimes(1);
  });
});
