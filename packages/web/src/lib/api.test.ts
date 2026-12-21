import { afterEach, describe, expect, it, vi } from 'vitest';

import {
  fetchAuthorizeContext,
  fetchConfig,
  fetchTools,
  finishRedirectSignIn,
  pollDeviceSignIn,
  startDeviceSignIn,
  startRedirectSignIn,
  submitConsent,
} from './api';

function mockFetch(status: number, body: unknown) {
  const fn = vi.fn<typeof fetch>(() => Promise.resolve(new Response(JSON.stringify(body), { status })));
  vi.stubGlobal('fetch', fn);
  return fn;
}

afterEach(() => vi.unstubAllGlobals());

describe('fetchTools', () => {
  it('returns the tools array', async () => {
    mockFetch(200, {
      tools: [{ name: 'a', description: 'd', readOnly: true, destructive: false, inputSchema: {} }],
    });
    expect(await fetchTools()).toHaveLength(1);
  });

  it('surfaces backend errors', async () => {
    mockFetch(500, { error: 'tool catalog unavailable' });
    await expect(fetchTools()).rejects.toThrow('tool catalog unavailable');
  });

  it('falls back to the status when the body is not JSON', async () => {
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(new Response('boom', { status: 502 })));
    await expect(fetchTools()).rejects.toThrow('502');
  });
});

describe('fetchConfig', () => {
  it('reads the sign-in settings', async () => {
    const config = { providers: [], defaultProvider: 'outlook' };
    const fetchMock = mockFetch(200, config);
    expect(await fetchConfig()).toEqual(config);
    expect(fetchMock.mock.calls[0]?.[0]).toBe('/api/config');
  });
});

describe('sign-in', () => {
  it('starts and polls a device sign-in', async () => {
    const fetchMock = mockFetch(200, { status: 'pending' });
    await startDeviceSignIn('thunderbird');
    expect(await pollDeviceSignIn('h')).toEqual({ status: 'pending' });
    expect(fetchMock.mock.calls.map(([url, init]) => [url, init?.method, init?.body])).toEqual([
      ['/api/signin/device', 'POST', '{"provider":"thunderbird"}'],
      ['/api/signin/device/poll', 'POST', '{"handle":"h"}'],
    ]);
  });

  it('starts and finishes a browser sign-in', async () => {
    const fetchMock = mockFetch(200, { token: 't', account: { name: 'a', email: 'b' } });
    await startRedirectSignIn('outlook');
    expect(JSON.parse(fetchMock.mock.calls[0]?.[1]?.body as string)).toEqual({ provider: 'outlook' });
    expect((await finishRedirectSignIn('h', 'http://localhost/?code=c')).token).toBe('t');
    expect(fetchMock.mock.calls[1]?.[0]).toBe('/api/signin/redirect/finish');
    expect(JSON.parse(fetchMock.mock.calls[1]?.[1]?.body as string)).toEqual({
      handle: 'h',
      url: 'http://localhost/?code=c',
    });
  });
});

describe('consent', () => {
  it('reads the authorization request and submits the form', async () => {
    const fetchMock = mockFetch(200, { redirectHost: 'x', redirectUrl: 'https://x/cb?code=1' });
    await fetchAuthorizeContext('?a=1');
    expect(fetchMock.mock.calls[0]?.[0]).toBe('/oauth/request?a=1');
    expect(await submitConsent({ token: 't' })).toBe('https://x/cb?code=1');
    expect((fetchMock.mock.calls[1]?.[1]?.body as URLSearchParams).toString()).toBe('token=t');
  });
});
