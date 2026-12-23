import { McpClient, rpc } from '@mcp-commons/e2e';
import { describe, expect, it } from 'vitest';

import { signIn } from './helpers.ts';
import { ALICE, BOB } from './mock/microsoft.ts';
import { useWorld } from './world.ts';

describe('authentication on /mcp', () => {
  const world = useWorld();
  const profile = (headers: Record<string, string>) =>
    rpc(world.worker, headers, 'tools/call', { name: 'get_profile', arguments: {} });

  it('accepts the token as Authorization: Bearer or X-Outlook-Token', async () => {
    const { token } = await signIn(world.worker, world.microsoft, ALICE);
    for (const headers of [{ Authorization: `Bearer ${token}` }, { 'X-Outlook-Token': token }]) {
      const reply = await profile(headers);
      expect(reply.status).toBe(200);
    }
  });

  it('keeps users apart: each token opens its own mailbox', async () => {
    const alice = McpClient.bearer(world.worker, (await signIn(world.worker, world.microsoft, ALICE)).token);
    const bob = McpClient.bearer(world.worker, (await signIn(world.worker, world.microsoft, BOB)).token);
    expect((await alice.json<{ email: string }>('get_profile')).email).toBe(ALICE.email);
    expect((await bob.json<{ email: string }>('get_profile')).email).toBe(BOB.email);
  });

  it.each([
    ['no credentials', {}],
    ['a Basic header', { Authorization: 'Basic dXNlcjpwYXNz' }],
    ['an empty X-Outlook-Token', { 'X-Outlook-Token': '  ' }],
  ])('answers 401 with a challenge for %s, without contacting Microsoft', async (_name, headers) => {
    const reply = await profile(headers);
    expect(reply.status).toBe(401);
    expect(reply.headers.get('WWW-Authenticate')).toMatch(/^Bearer realm="outlook-mcp", resource_metadata=/);
    expect(world.microsoft.requests).toHaveLength(0);
  });

  it('answers 401 invalid_token for a forged or foreign sealed token', async () => {
    const reply = await profile({ Authorization: 'Bearer om1.AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA' });
    expect(reply.status).toBe(401);
    expect(reply.headers.get('WWW-Authenticate')).toContain('error="invalid_token"');
  });

  it('tells the model to sign in again once the Microsoft sign-in is revoked', async () => {
    const client = McpClient.bearer(world.worker, (await signIn(world.worker, world.microsoft, ALICE)).token);
    world.microsoft.revoke(ALICE);
    const result = await client.call('get_profile');
    expect(result.isError).toBe(true);
    expect(result.content[0]?.text).toMatch(/Sign in again/);
  });
});
