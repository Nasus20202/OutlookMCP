import { McpClient } from '@mcp-commons/e2e';
import { describe, expect, it } from 'vitest';

import { challengeOf, form, signIn } from './helpers.ts';
import { ALICE } from './mock/microsoft.ts';
import { useWorld, type World } from './world.ts';

const REDIRECT = 'https://chat.example.com/callback';
const VERIFIER = 'v'.repeat(64);

interface Tokens {
  access_token: string;
  refresh_token: string;
  error?: string;
}

async function register(world: World): Promise<string> {
  const res = await world.worker.fetch('/oauth/register', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ redirect_uris: [REDIRECT], client_name: 'E2E client' }),
  });
  expect(res.status).toBe(201);
  return ((await res.json()) as { client_id: string }).client_id;
}

const params = (clientId: string) => ({
  response_type: 'code',
  client_id: clientId,
  redirect_uri: REDIRECT,
  code_challenge: challengeOf(VERIFIER),
  code_challenge_method: 'S256',
  state: 's1',
});

describe('OAuth for MCP clients', () => {
  const world = useWorld({}, { clearLogs: true });

  async function connect() {
    const clientId = await register(world);
    const query = new URLSearchParams(params(clientId)).toString();
    const redirect = await world.worker.fetch(`/oauth/authorize?${query}`);
    expect(redirect.status).toBe(302);
    expect(redirect.headers.get('Location')).toBe(`/connect?${query}`);

    // The consent page signs the user in to Microsoft, then submits the token it got.
    const { token } = await signIn(world.worker, world.microsoft, ALICE);
    const consent = await world.worker.fetch('/oauth/authorize', form({ ...params(clientId), token }));
    const callback = new URL(((await consent.json()) as { redirectUrl: string }).redirectUrl);
    expect(callback.searchParams.get('state')).toBe('s1');

    const res = await world.worker.fetch(
      '/oauth/token',
      form({
        grant_type: 'authorization_code',
        code: callback.searchParams.get('code') ?? '',
        redirect_uri: REDIRECT,
        code_verifier: VERIFIER,
        client_id: clientId,
      }),
    );
    expect(res.status).toBe(200);
    return (await res.json()) as Tokens;
  }

  it('discovers, registers, consents and serves MCP with the issued access token', async () => {
    const meta = (await (await world.worker.fetch('/.well-known/oauth-authorization-server')).json()) as {
      token_endpoint: string;
    };
    expect(meta.token_endpoint).toMatch(/\/oauth\/token$/);
    const tokens = await connect();
    const profile = await McpClient.bearer(world.worker, tokens.access_token).json<{ email: string }>(
      'get_profile',
    );
    expect(profile.email).toBe(ALICE.email);
  });

  it('refreshes through Microsoft, and the new access token works', async () => {
    const tokens = await connect();
    const res = await world.worker.fetch(
      '/oauth/token',
      form({ grant_type: 'refresh_token', refresh_token: tokens.refresh_token }),
    );
    const renewed = (await res.json()) as Tokens;
    expect(res.status).toBe(200);
    expect(renewed.access_token).not.toBe(tokens.access_token);
    expect(
      (await McpClient.bearer(world.worker, renewed.access_token).json<{ email: string }>('get_profile'))
        .email,
    ).toBe(ALICE.email);
  });

  it('refuses to refresh once the user revoked the app at Microsoft', async () => {
    const tokens = await connect();
    world.microsoft.revoke(ALICE);
    const res = await world.worker.fetch(
      '/oauth/token',
      form({ grant_type: 'refresh_token', refresh_token: tokens.refresh_token }),
    );
    expect(res.status).toBe(400);
    expect(((await res.json()) as Tokens).error).toBe('invalid_grant');
  });

  it('never logs a secret of the flow', async () => {
    const tokens = await connect();
    const raw = await world.worker.rawLogs();
    for (const secret of [tokens.access_token, tokens.refresh_token, VERIFIER, 'rt-', 'at-'])
      expect(raw).not.toContain(secret);
  });
});
