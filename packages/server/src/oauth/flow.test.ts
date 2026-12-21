import { describe, expect, it, vi } from 'vitest';

import { credentialFor, MCP_HEADERS, setup as setupApp } from '../app-test-utils.ts';
import { type Responder, TEST_SECRET, tokenReply } from '../test-utils.ts';
import { pkceChallenge } from './encoding.ts';
import { Sealer } from './sealer.ts';
import { refreshSeal, SealKind } from './types.ts';

const ORIGIN = 'https://mcp.example.com';
const REDIRECT = 'https://chatgpt.example/callback';
const VERIFIER = 'v'.repeat(64);
const SIGNED_IN = 'refresh-from-sign-in';

function setup(graph: Responder = () => ({ displayName: 'Ann' }), login?: Responder) {
  const h = setupApp(graph, login);
  const request = (path: string, init?: RequestInit) => h.app.request(`${ORIGIN}${path}`, init);
  return { ...h, request };
}

type Harness = ReturnType<typeof setup>;

const form = (fields: Record<string, string>): RequestInit => ({
  method: 'POST',
  headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
  body: new URLSearchParams(fields),
});

async function register(h: Harness, redirectUris = [REDIRECT]): Promise<string> {
  const res = await h.request('/oauth/register', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ redirect_uris: redirectUris, client_name: 'ChatGPT' }),
  });
  expect(res.status).toBe(201);
  return (await res.json<{ client_id: string }>()).client_id;
}

async function authorizeParams(clientId: string, redirectUri = REDIRECT) {
  return {
    response_type: 'code',
    client_id: clientId,
    redirect_uri: redirectUri,
    code_challenge: await pkceChallenge(VERIFIER),
    code_challenge_method: 'S256',
    state: 'xyz',
  };
}

/** Runs register → consent (with a token from the sign-in) and returns the client id and the authorization code. */
async function obtainCode(h: Harness) {
  const clientId = await register(h);
  const params = await authorizeParams(clientId);
  const res = await h.request('/oauth/authorize', form({ ...params, token: await credentialFor(SIGNED_IN) }));
  expect(res.status).toBe(200);
  const location = new URL((await res.json<{ redirectUrl: string }>()).redirectUrl);
  expect(`${location.origin}${location.pathname}`).toBe(REDIRECT);
  expect(location.searchParams.get('state')).toBe('xyz');
  return { clientId, code: location.searchParams.get('code') ?? '' };
}

interface TokenReply {
  access_token: string;
  refresh_token: string;
  token_type: string;
  expires_in: number;
  error?: string;
  error_description?: string;
}

const exchange = async (h: Harness, fields: Record<string, string>) => {
  const res = await h.request('/oauth/token', form(fields));
  return { status: res.status, body: await res.json<TokenReply>() };
};

async function tokens(h: Harness) {
  const { clientId, code } = await obtainCode(h);
  const { body } = await exchange(h, {
    grant_type: 'authorization_code',
    code,
    redirect_uri: REDIRECT,
    code_verifier: VERIFIER,
    client_id: clientId,
  });
  return { clientId, code, ...body };
}

describe('OAuth discovery', () => {
  it('advertises the endpoints', async () => {
    const h = setup();
    const resource = await (await h.request('/.well-known/oauth-protected-resource/mcp')).json();
    expect(resource).toMatchObject({ resource: `${ORIGIN}/mcp`, authorization_servers: [ORIGIN] });

    const server = await (await h.request('/.well-known/oauth-authorization-server')).json();
    expect(server).toMatchObject({
      issuer: ORIGIN,
      authorization_endpoint: `${ORIGIN}/oauth/authorize`,
      token_endpoint: `${ORIGIN}/oauth/token`,
      registration_endpoint: `${ORIGIN}/oauth/register`,
      code_challenge_methods_supported: ['S256'],
    });
  });

  it.each([
    ['/.well-known/oauth-protected-resource', 'resource'],
    ['/.well-known/oauth-protected-resource/mcp', 'resource'],
    ['/.well-known/oauth-authorization-server', 'issuer'],
    ['/.well-known/oauth-authorization-server/mcp', 'issuer'],
  ])('serves %s, with or without the resource path after it', async (path, field) => {
    const res = await setup().request(path);
    expect(res.status).toBe(200);
    expect(res.headers.get('Access-Control-Allow-Origin')).toBe('*');
    expect(await res.json()).toHaveProperty(field);
  });
});

describe('client registration', () => {
  it.each([[[]], [['http://evil.example/cb']], [['not a url']], [['https://a.example/cb#frag']]])(
    'rejects redirect URIs %j',
    async (uris) => {
      const res = await setup().request('/oauth/register', {
        method: 'POST',
        body: JSON.stringify({ redirect_uris: uris }),
      });
      expect(res.status).toBe(400);
    },
  );

  it('accepts loopback http for native clients', async () => {
    expect(await register(setup(), ['http://127.0.0.1:33418/cb'])).toMatch(/^om1\./);
  });
});

describe('registration edges', () => {
  it('rejects a body that is not JSON', async () => {
    expect((await setup().request('/oauth/register', { method: 'POST', body: 'nope' })).status).toBe(400);
  });
});

describe('authorization', () => {
  it('issues a code without state when the client sent none', async () => {
    const h = setup();
    const { state: _state, ...params } = await authorizeParams(await register(h));
    const res = await h.request('/oauth/authorize', form({ ...params, token: await credentialFor() }));
    const url = new URL((await res.json<{ redirectUrl: string }>()).redirectUrl);
    expect(url.searchParams.has('state')).toBe(false);
    expect(url.searchParams.get('code')).toMatch(/^om1\./);
  });

  it('refuses a consent for an unknown client', async () => {
    const h = setup();
    const res = await h.request(
      '/oauth/authorize',
      form({ ...(await authorizeParams('om1.unknown')), token: await credentialFor() }),
    );
    expect(res.status).toBe(400);
  });

  it('sends the user to the consent screen of the setup app, keeping the request', async () => {
    const h = setup();
    const params = new URLSearchParams(await authorizeParams(await register(h)));
    const res = await h.request(`/oauth/authorize?${params.toString()}`);
    expect(res.status).toBe(302);
    expect(res.headers.get('Location')).toBe(`/connect?${params.toString()}`);
    expect(res.headers.get('Cache-Control')).toBe('no-store');
  });

  it('tells the consent screen who is asking', async () => {
    const h = setup();
    const params = new URLSearchParams(await authorizeParams(await register(h)));
    const res = await h.request(`/oauth/request?${params.toString()}`);
    expect(res.status).toBe(200);
    expect(await res.json()).toEqual({ redirectHost: 'chatgpt.example' });
    expect(h.microsoft.calls).toHaveLength(0);
  });

  it('rejects a malformed request and an unknown client', async () => {
    const h = setup();
    expect((await h.request('/oauth/request?response_type=code')).status).toBe(400);
    const params = new URLSearchParams(await authorizeParams('om1.unknown'));
    const res = await h.request(`/oauth/request?${params.toString()}`);
    expect(res.status).toBe(400);
    expect(await res.json()).toEqual({ error: 'Unknown client. Remove and re-add the connector.' });
  });

  it('never redirects to an unregistered address', async () => {
    const h = setup();
    const params = new URLSearchParams(
      await authorizeParams(await register(h), 'https://attacker.example/cb'),
    );
    const res = await h.request(`/oauth/request?${params.toString()}`);
    expect(res.status).toBe(400);
    expect(res.headers.get('Location')).toBeNull();

    const post = await h.request(
      '/oauth/authorize',
      form({
        ...(await authorizeParams(await register(h), 'https://attacker.example/cb')),
        token: await credentialFor(),
      }),
    );
    expect(post.status).toBe(400);
    expect(post.headers.get('Location')).toBeNull();
  });

  it('requires PKCE S256', async () => {
    const h = setup();
    const params = new URLSearchParams({
      ...(await authorizeParams(await register(h))),
      code_challenge_method: 'plain',
    });
    expect((await h.request(`/oauth/request?${params.toString()}`)).status).toBe(400);
  });

  it('refuses a consent without a valid sign-in, logging why without the token', async () => {
    const h = setup();
    const params = await authorizeParams(await register(h));
    for (const token of [
      'not-sealed',
      'om1.forged',
      await new Sealer(TEST_SECRET).seal(SealKind.Access, { refreshToken: 'x' }),
    ]) {
      const res = await h.request('/oauth/authorize', form({ ...params, token }));
      expect(res.status).toBe(400);
      expect(await res.json()).toEqual({ error: 'The sign-in has expired or is not valid. Sign in again.' });
    }
    const lines = h.logs.map((l) => JSON.parse(l) as Record<string, unknown>);
    expect(lines.find((l) => l.msg === 'oauth consent rejected: bad_token')).toMatchObject({
      level: 'warn',
      redirectHost: 'chatgpt.example',
    });
    expect(lines.some((l) => l.msg === 'oauth code issued')).toBe(false);
  });

  it('rejects an incomplete consent form', async () => {
    const h = setup();
    const res = await h.request('/oauth/authorize', form(await authorizeParams(await register(h))));
    expect(res.status).toBe(400);
  });
});

describe('token endpoint', () => {
  it('runs the whole flow and then serves MCP with the access token', async () => {
    const h = setup();
    const body = await tokens(h);
    expect(body.token_type).toBe('Bearer');
    expect(body.expires_in).toBe(12 * 60 * 60);
    expect(body.access_token).not.toContain(SIGNED_IN);

    const res = await h.request('/mcp', {
      method: 'POST',
      headers: { ...MCP_HEADERS, Authorization: `Bearer ${body.access_token}` },
      body: JSON.stringify({
        jsonrpc: '2.0',
        id: 1,
        method: 'tools/call',
        params: { name: 'get_profile', arguments: {} },
      }),
    });
    expect(res.status).toBe(200);
    await res.text();
    expect(h.microsoft.calls[0]?.body).toMatchObject({
      grant_type: 'refresh_token',
      refresh_token: SIGNED_IN,
    });
  });

  it('rejects a wrong PKCE verifier, redirect or client', async () => {
    const h = setup();
    const { clientId, code } = await obtainCode(h);
    const good = {
      grant_type: 'authorization_code',
      code,
      redirect_uri: REDIRECT,
      code_verifier: VERIFIER,
      client_id: clientId,
    };
    for (const bad of [
      { code_verifier: 'w'.repeat(64) },
      { redirect_uri: 'https://attacker.example/cb' },
      { client_id: 'other' },
    ]) {
      const { status, body } = await exchange(h, { ...good, ...bad });
      expect(status).toBe(400);
      expect(body.error).toBe('invalid_grant');
    }
    expect((await exchange(h, good)).status).toBe(200);
  });

  it('rejects an expired code', async () => {
    vi.useFakeTimers();
    try {
      const h = setup();
      const { clientId, code } = await obtainCode(h);
      vi.advanceTimersByTime(61_000);
      const { status } = await exchange(h, {
        grant_type: 'authorization_code',
        code,
        redirect_uri: REDIRECT,
        code_verifier: VERIFIER,
        client_id: clientId,
      });
      expect(status).toBe(400);
    } finally {
      vi.useRealTimers();
    }
  });

  it('refreshes by renewing the Microsoft refresh token inside', async () => {
    const h = setup(undefined, () => tokenReply('renewed-at-microsoft'));
    const first = await tokens(h);
    const refreshed = await exchange(h, { grant_type: 'refresh_token', refresh_token: first.refresh_token });
    expect(refreshed.status).toBe(200);
    expect(h.microsoft.calls.at(-1)?.body).toMatchObject({
      grant_type: 'refresh_token',
      refresh_token: SIGNED_IN,
    });
    const inside = await new Sealer(TEST_SECRET).open(
      SealKind.Refresh,
      refreshed.body.refresh_token,
      refreshSeal,
    );
    expect(inside?.refreshToken).toBe('renewed-at-microsoft');
  });

  it('turns a revoked Microsoft sign-in into invalid_grant, and an outage into temporarily_unavailable', async () => {
    let answer: () => unknown = () =>
      Response.json({ error: 'invalid_grant', error_description: 'AADSTS50173' }, { status: 400 });
    const h = setup(undefined, () => answer());
    const first = await tokens(h);
    const revoked = await exchange(h, { grant_type: 'refresh_token', refresh_token: first.refresh_token });
    expect(revoked).toMatchObject({ status: 400, body: { error: 'invalid_grant' } });
    expect(revoked.body.error_description).toMatch(/Sign in again/);

    answer = () => new Response('down', { status: 503 });
    const down = await exchange(h, { grant_type: 'refresh_token', refresh_token: first.refresh_token });
    expect(down.body.error).toBe('temporarily_unavailable');
  });

  it('does not accept an access token as a refresh token, or a refresh token of another client', async () => {
    const h = setup();
    const first = await tokens(h);
    expect(
      (await exchange(h, { grant_type: 'refresh_token', refresh_token: first.access_token })).status,
    ).toBe(400);
    const other = await exchange(h, {
      grant_type: 'refresh_token',
      refresh_token: first.refresh_token,
      client_id: 'x',
    });
    expect(other.body.error).toBe('invalid_grant');
  });

  it('rejects an unknown grant type', async () => {
    const { status, body } = await exchange(setup(), { grant_type: 'password' });
    expect(status).toBe(400);
    expect(body.error).toBe('invalid_request');
  });

  it('logs each step of the flow by outcome, never a secret', async () => {
    const h = setup();
    const { clientId, code, access_token, refresh_token } = await tokens(h);
    await exchange(h, {
      grant_type: 'authorization_code',
      code,
      redirect_uri: REDIRECT,
      code_verifier: 'w'.repeat(64),
      client_id: clientId,
    });
    const msgs = h.logs.map((l) => String((JSON.parse(l) as { msg: unknown }).msg));
    expect(msgs).toContain('oauth client registered');
    expect(msgs).toContain('oauth code issued');
    expect(msgs).toContain('oauth token issued (authorization_code)');
    expect(msgs).toContain('oauth token rejected: invalid_grant');
    const all = h.logs.join('\n');
    for (const secret of [SIGNED_IN, code, access_token, refresh_token, TEST_SECRET, VERIFIER])
      expect(all).not.toContain(secret);
  });

  it('refuses oversized OAuth requests', async () => {
    const res = await setup().request(
      '/oauth/token',
      form({ grant_type: 'refresh_token', refresh_token: 'x'.repeat(40_000) }),
    );
    expect(res.status).toBe(413);
  });
});
