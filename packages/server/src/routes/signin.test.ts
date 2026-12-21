import type {
  DevicePollResponse,
  DeviceStartResponse,
  RedirectStartResponse,
  SignInResult,
} from '@outlook-mcp/shared';
import { describe, expect, it } from 'vitest';

import { setup } from '../app-test-utils.ts';
import { pkceChallenge } from '../oauth/encoding.ts';
import { Sealer } from '../oauth/sealer.ts';
import { credentialSeal, SealKind } from '../oauth/types.ts';
import {
  graphError,
  MS_ACCESS,
  MS_REFRESH,
  type RecordedCall,
  TEST_CLIENT,
  TEST_SECRET,
  testConfig,
  tokenReply,
} from '../test-utils.ts';
import { claimsAccount } from './signin.ts';

type App = ReturnType<typeof setup>['app'];

const post = (app: App, path: string, body?: unknown) =>
  app.request(path, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    ...(body !== undefined && { body: JSON.stringify(body) }),
  });

const me = { displayName: 'Ann Example', mail: null, userPrincipalName: 'ann@contoso.com' };

const DEVICE = {
  device_code: 'device-secret',
  user_code: 'ABCD-EFGH',
  verification_uri: 'https://microsoft.com/devicelogin',
  expires_in: 900,
  interval: 5,
};

/** Sign-in answers: the device code for /devicecode, `token` for /token. */
const login =
  (token: () => unknown = () => tokenReply()) =>
  (call: RecordedCall) =>
    call.url.pathname.endsWith('/devicecode') ? DEVICE : token();

const pending = () =>
  Response.json(
    { error: 'authorization_pending', error_description: 'AADSTS70016: pending' },
    { status: 400 },
  );

async function credential(token: string) {
  return new Sealer(TEST_SECRET).open(SealKind.Credential, token, credentialSeal);
}

describe('device-code sign-in', () => {
  it('starts with a code to type and an opaque handle', async () => {
    const { app } = setup(undefined, login());
    const res = await post(app, '/api/signin/device');
    expect(res.status).toBe(200);
    expect(res.headers.get('Cache-Control')).toBe('no-store');
    const body = await res.json<DeviceStartResponse>();
    expect(body).toMatchObject({
      userCode: 'ABCD-EFGH',
      verificationUri: DEVICE.verification_uri,
      interval: 5,
    });
    expect(body.handle).toMatch(/^om1\./);
    expect(body.handle).not.toContain('device-secret');
  });

  it('says pending until the user is done, then hands out a credential and the account', async () => {
    let done = false;
    const { app, microsoft, logs } = setup(
      () => me,
      login(() => (done ? tokenReply() : pending())),
    );
    const { handle } = await (await post(app, '/api/signin/device')).json<DeviceStartResponse>();

    expect(await (await post(app, '/api/signin/device/poll', { handle })).json()).toEqual({
      status: 'pending',
    });
    done = true;
    const res = await post(app, '/api/signin/device/poll', { handle });
    const body = await res.json<DevicePollResponse & Partial<SignInResult>>();
    expect(body.status).toBe('done');
    expect(body.account).toEqual({ name: 'Ann Example', email: 'ann@contoso.com' });
    expect(await credential(body.token ?? '')).toMatchObject({
      refreshToken: MS_REFRESH,
      provider: 'outlook',
    });
    expect(body.token).not.toContain(MS_REFRESH);

    const polls = microsoft.calls.filter((c) => c.url.pathname.endsWith('/token'));
    expect(polls.every((c) => (c.body as Record<string, string>).device_code === 'device-secret')).toBe(true);
    expect(microsoft.graphCalls()[0]?.headers.get('Authorization')).toBe(`Bearer ${MS_ACCESS}`);
    expect(logs.join('\n')).not.toMatch(/device-secret|ms-refresh|ms-access|Ann Example|ann@contoso/);
  });

  it('refuses a handle that is not ours', async () => {
    const { app, microsoft } = setup();
    const res = await post(app, '/api/signin/device/poll', { handle: 'om1.forged' });
    expect(res.status).toBe(400);
    expect(await res.json()).toEqual({ error: 'This sign-in code has expired. Start again.' });
    expect(microsoft.calls).toHaveLength(0);
  });

  it('passes on why Microsoft refused', async () => {
    const declined = () =>
      Response.json({ error: 'authorization_declined', error_description: 'AADSTS70000' }, { status: 400 });
    const { app } = setup(undefined, login(declined));
    const { handle } = await (await post(app, '/api/signin/device')).json<DeviceStartResponse>();
    const res = await post(app, '/api/signin/device/poll', { handle });
    expect(res.status).toBe(400);
    expect(await res.json()).toEqual({ error: 'The sign-in was declined.' });
  });

  it('rejects a malformed poll', async () => {
    const { app } = setup();
    expect((await post(app, '/api/signin/device/poll', {})).status).toBe(400);
    expect((await app.request('/api/signin/device/poll', { method: 'POST', body: 'nope' })).status).toBe(400);
  });

  it('reports Microsoft being down as a bad gateway', async () => {
    const { app } = setup(undefined, () => new Response('down', { status: 503 }));
    expect((await post(app, '/api/signin/device')).status).toBe(502);
  });
});

describe('choosing a provider', () => {
  it('starts a device sign-in with the chosen provider’s client', async () => {
    const { app, microsoft } = setup(undefined, login());
    const res = await post(app, '/api/signin/device', { provider: 'thunderbird' });
    expect(res.status).toBe(200);
    expect(microsoft.calls[0]?.body).toMatchObject({
      client_id: 'other-client',
      scope: 'offline_access https://graph.microsoft.com/Mail.ReadWrite',
    });
    const { handle } = await res.json<DeviceStartResponse>();
    const poll = await post(app, '/api/signin/device/poll', { handle });
    expect(poll.status).toBe(200);
    expect(microsoft.calls[1]?.body).toMatchObject({ client_id: 'other-client' });
  });

  it('starts a browser sign-in with the chosen provider’s client and redirect', async () => {
    const { app } = setup();
    const res = await post(app, '/api/signin/redirect', { provider: 'thunderbird' });
    const { authorizeUrl } = await res.json<RedirectStartResponse>();
    const url = new URL(authorizeUrl);
    expect(url.searchParams.get('client_id')).toBe('other-client');
    expect(url.searchParams.get('redirect_uri')).toBe('http://localhost:53682');
  });

  it('uses the default provider when none is chosen', async () => {
    const { app } = setup();
    const res = await post(app, '/api/signin/redirect', {});
    const { authorizeUrl } = await res.json<RedirectStartResponse>();
    expect(new URL(authorizeUrl).searchParams.get('client_id')).toBe('test-client');
  });

  it('refuses a provider it does not know', async () => {
    const { app, microsoft } = setup();
    const res = await post(app, '/api/signin/device', { provider: 'gmail' });
    expect(res.status).toBe(400);
    expect(await res.json()).toEqual({ error: 'Unknown sign-in provider.' });
    expect(microsoft.calls).toHaveLength(0);
  });

  it('refuses a provider this server is not configured with', async () => {
    const { app, microsoft } = setup(undefined, undefined, testConfig({ providers: [TEST_CLIENT] }));
    const res = await post(app, '/api/signin/redirect', { provider: 'thunderbird' });
    expect(res.status).toBe(400);
    expect(await res.json()).toEqual({ error: 'Unknown sign-in provider.' });
    expect(microsoft.calls).toHaveLength(0);
  });
});

describe('browser (redirect) sign-in', () => {
  async function start(app: App) {
    const body = await (await post(app, '/api/signin/redirect')).json<RedirectStartResponse>();
    const url = new URL(body.authorizeUrl);
    return {
      ...body,
      state: url.searchParams.get('state') ?? '',
      challenge: url.searchParams.get('code_challenge'),
    };
  }

  it('starts with a Microsoft address carrying PKCE and a fresh state', async () => {
    const { app } = setup();
    const a = await start(app);
    const b = await start(app);
    expect(a.authorizeUrl).toMatch(
      /^https:\/\/login\.microsoftonline\.com\/common\/oauth2\/v2\.0\/authorize\?/,
    );
    expect(a.challenge).toMatch(/^[\w-]{43}$/);
    expect(a.state).not.toBe(b.state);
    expect(a.handle).not.toContain(a.state);
  });

  it('finishes with the pasted address: redeems the code with the matching verifier', async () => {
    const { app, microsoft } = setup(() => me);
    const { handle, state, challenge } = await start(app);
    const res = await post(app, '/api/signin/redirect/finish', {
      handle,
      url: `http://localhost/?code=the-code&state=${state}&session_state=x`,
    });
    expect(res.status).toBe(200);
    const body = await res.json<SignInResult>();
    expect(body.account.email).toBe('ann@contoso.com');
    expect(await credential(body.token)).toMatchObject({ refreshToken: MS_REFRESH, provider: 'outlook' });

    const redeem = microsoft.calls[0]?.body as Record<string, string>;
    expect(redeem).toMatchObject({ grant_type: 'authorization_code', code: 'the-code' });
    expect(await pkceChallenge(redeem.code_verifier ?? '')).toBe(challenge);
  });

  it('refuses an address from another sign-in', async () => {
    const { app, microsoft } = setup();
    const { handle } = await start(app);
    const res = await post(app, '/api/signin/redirect/finish', {
      handle,
      url: 'http://localhost/?code=c&state=other',
    });
    expect(res.status).toBe(400);
    expect(await res.json()).toEqual({
      error: 'That address belongs to another sign-in. Use the newest one.',
    });
    expect(microsoft.calls).toHaveLength(0);
  });

  it('refuses an expired or forged handle', async () => {
    const { app } = setup();
    const res = await post(app, '/api/signin/redirect/finish', {
      handle: 'nope',
      url: 'http://localhost/?code=c&state=s',
    });
    expect(await res.json()).toEqual({ error: 'This sign-in has expired. Start again.' });
  });

  it('explains an address without a code', async () => {
    const { app } = setup();
    const { handle } = await start(app);
    const res = await post(app, '/api/signin/redirect/finish', {
      handle,
      url: 'http://localhost/?error=access_denied&error_description=User+cancelled',
    });
    expect(res.status).toBe(400);
    expect(await res.json()).toEqual({ error: 'Microsoft refused the sign-in: User cancelled' });
  });

  it('fails when the account cannot be read', async () => {
    const { app } = setup(() => graphError(403, 'ErrorAccessDenied', 'no'));
    const { handle, state } = await start(app);
    const res = await post(app, '/api/signin/redirect/finish', {
      handle,
      url: `http://localhost/?code=c&state=${state}`,
    });
    expect(res.status).toBe(502);
  });

  it('names the account by its address when it has no display name', async () => {
    const { app } = setup(() => ({ mail: 'x@example.com' }));
    const { handle, state } = await start(app);
    const res = await post(app, '/api/signin/redirect/finish', {
      handle,
      url: `http://localhost/?code=c&state=${state}`,
    });
    expect((await res.json<SignInResult>()).account).toEqual({
      name: 'x@example.com',
      email: 'x@example.com',
    });
  });
});

describe('sign-in edges', () => {
  it('names an account with neither address nor name by nothing', async () => {
    const { app } = setup(() => ({}));
    const started = await (await post(app, '/api/signin/redirect')).json<RedirectStartResponse>();
    const state = new URL(started.authorizeUrl).searchParams.get('state') ?? '';
    const res = await post(app, '/api/signin/redirect/finish', {
      handle: started.handle,
      url: `http://localhost/?code=c&state=${state}`,
    });
    expect((await res.json<SignInResult>()).account).toEqual({ name: '', email: '' });
  });

  it('rejects a finish request that is not JSON', async () => {
    const { app } = setup();
    expect((await app.request('/api/signin/redirect/finish', { method: 'POST', body: 'x' })).status).toBe(
      400,
    );
  });
});

describe('sign-in when Graph throttles', () => {
  const claimsToken = (claims: object) =>
    `header.${btoa(JSON.stringify(claims)).replaceAll('+', '-').replaceAll('/', '_').replace(/=+$/, '')}.signature`;

  it('finishes from the token claims when /me stays throttled after retries', async () => {
    const token = claimsToken({ name: 'Ann Example', upn: 'ann@contoso.com' });
    const throttled = () => graphError(429, 'TooManyRequests', 'Too many requests.');
    const { app, logs } = setup(
      (call) => (call.url.pathname.endsWith('/me') ? throttled() : me),
      login(() => tokenReply(MS_REFRESH, token)),
    );
    const started = await (await post(app, '/api/signin/redirect')).json<RedirectStartResponse>();
    const state = new URL(started.authorizeUrl).searchParams.get('state') ?? '';
    const res = await post(app, '/api/signin/redirect/finish', {
      handle: started.handle,
      url: `http://localhost?code=c&state=${state}`,
    });
    expect(res.status).toBe(200);
    expect((await res.json<SignInResult>()).account).toEqual({
      name: 'Ann Example',
      email: 'ann@contoso.com',
    });
    expect(logs.join('\n')).toContain('graph throttled');
  });

  it('still fails on other Graph errors', async () => {
    const { app } = setup(() => graphError(500, 'InternalServerError', 'boom'));
    const started = await (await post(app, '/api/signin/redirect')).json<RedirectStartResponse>();
    const state = new URL(started.authorizeUrl).searchParams.get('state') ?? '';
    const res = await post(app, '/api/signin/redirect/finish', {
      handle: started.handle,
      url: `http://localhost?code=c&state=${state}`,
    });
    expect(res.status).toBe(502);
  });

  it('reads the account from the claims, coping with what is missing', () => {
    expect(claimsAccount(claimsToken({ preferred_username: 'ann@live.com' }))).toEqual({
      name: 'ann@live.com',
      email: 'ann@live.com',
    });
    expect(claimsAccount(claimsToken({ unique_name: 'u@x', name: 'Name' }))).toEqual({
      name: 'Name',
      email: 'u@x',
    });
    expect(claimsAccount('not-a-jwt')).toEqual({ name: '', email: '' });
    expect(claimsAccount('a.!!!.c')).toEqual({ name: '', email: '' });
    expect(claimsAccount(claimsToken({}))).toEqual({ name: '', email: '' });
  });
});
