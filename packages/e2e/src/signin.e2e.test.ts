import { McpClient } from '@mcp-commons/e2e';
import type { DevicePollResponse, DeviceStartResponse, RedirectStartResponse } from '@outlook-mcp/shared';
import { describe, expect, it } from 'vitest';

import { postJson, signIn } from './helpers.ts';
import { ALICE, BOB } from './mock/microsoft.ts';
import { useWorld } from './world.ts';

describe('signing in on the setup page', () => {
  const world = useWorld({}, { clearLogs: true });

  it('browser sign-in: the pasted address becomes a token that opens the right mailbox', async () => {
    const { token, account } = await signIn(world.worker, world.microsoft, ALICE);
    expect(account).toEqual({ name: ALICE.name, email: ALICE.email });
    expect(token).toMatch(/^om1\./);

    const profile = await McpClient.bearer(world.worker, token).json<{ email: string }>('get_profile');
    expect(profile.email).toBe(ALICE.email);
  });

  it('asks Microsoft for the default provider’s client and redirect, with PKCE', async () => {
    const res = await postJson(world.worker, '/api/signin/redirect', {});
    const { authorizeUrl } = (await res.json()) as RedirectStartResponse;
    const url = new URL(authorizeUrl);
    expect(url.host).toBe('login.microsoftonline.com');
    expect(url.searchParams.get('client_id')).toBe('e2e-outlook-client');
    expect(url.searchParams.get('redirect_uri')).toBe(
      'https://login.microsoftonline.com/common/oauth2/nativeclient',
    );
    expect(url.searchParams.get('code_challenge_method')).toBe('S256');
    expect(url.searchParams.get('scope')).toContain('https://graph.microsoft.com/Mail.ReadWrite');
  });

  it('uses the Thunderbird client when the user picks it, and its token keeps working', async () => {
    const res = await postJson(world.worker, '/api/signin/redirect', { provider: 'thunderbird' });
    const { authorizeUrl, handle } = (await res.json()) as RedirectStartResponse;
    const url = new URL(authorizeUrl);
    expect(url.searchParams.get('client_id')).toBe('e2e-thunderbird-client');
    expect(url.searchParams.get('redirect_uri')).toBe('http://localhost');

    const pasted = world.microsoft.signInAtAuthorizeUrl(authorizeUrl, ALICE);
    const done = await postJson(world.worker, '/api/signin/redirect/finish', { handle, url: pasted });
    expect(done.status).toBe(200);
    const { token } = (await done.json()) as { token: string };
    world.microsoft.requests.length = 0;
    expect((await McpClient.bearer(world.worker, token).json<{ email: string }>('get_profile')).email).toBe(
      ALICE.email,
    );
    // The refresh token is traded with the client that issued it.
    expect(world.microsoft.requests[0]?.body).toMatchObject({ client_id: 'e2e-thunderbird-client' });
  });

  it('a code cannot be redeemed twice', async () => {
    const started = (await (
      await postJson(world.worker, '/api/signin/redirect', {})
    ).json()) as RedirectStartResponse;
    const pasted = world.microsoft.signInAtAuthorizeUrl(started.authorizeUrl, BOB);
    expect(
      (await postJson(world.worker, '/api/signin/redirect/finish', { handle: started.handle, url: pasted }))
        .status,
    ).toBe(200);
    const again = await postJson(world.worker, '/api/signin/redirect/finish', {
      handle: started.handle,
      url: pasted,
    });
    expect(again.status).toBe(400);
    expect(((await again.json()) as { error: string }).error).toMatch(/expired or was revoked/);
  });

  it('device sign-in: pending until approved, then done', async () => {
    const started = (await (
      await postJson(world.worker, '/api/signin/device', {})
    ).json()) as DeviceStartResponse;
    const poll = async () =>
      (await (
        await postJson(world.worker, '/api/signin/device/poll', { handle: started.handle })
      ).json()) as DevicePollResponse;
    expect(await poll()).toEqual({ status: 'pending' });
    world.microsoft.approveDevice(started.userCode, BOB);
    const done = await poll();
    expect(done).toMatchObject({ status: 'done', account: { email: BOB.email } });
  });

  it('logs the sign-ins without tokens, codes or the account', async () => {
    const { token } = await signIn(world.worker, world.microsoft, ALICE);
    const raw = await world.worker.rawLogs();
    expect(raw).toContain('signin redirect completed');
    for (const secret of [token, ALICE.email, ALICE.name, 'code=', 'rt-', 'at-'])
      expect(raw).not.toContain(secret);
  });
});
