import type { DevicePollResponse, DeviceStartResponse, RedirectStartResponse } from '@outlook-mcp/shared';
import { describe, expect, it } from 'vitest';

import { postJson, signIn } from './helpers.ts';
import { McpClient } from './mcp.ts';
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

  it('asks Microsoft for the loopback redirect, with PKCE, as the configured client', async () => {
    const res = await postJson(world.worker, '/api/signin/redirect', {});
    const { authorizeUrl } = (await res.json()) as RedirectStartResponse;
    const url = new URL(authorizeUrl);
    expect(url.host).toBe('login.microsoftonline.com');
    expect(url.searchParams.get('client_id')).toBe('e2e-client');
    expect(url.searchParams.get('redirect_uri')).toBe(
      'msauth://com.microsoft.office.outlook/fcg80qvoM1YMKJZibjBwQcDfOno%3D',
    );
    expect(url.searchParams.get('code_challenge_method')).toBe('S256');
    expect(url.searchParams.get('scope')).toContain('https://graph.microsoft.com/Mail.ReadWrite');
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
