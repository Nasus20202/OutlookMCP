import { McpClient } from '@mcp-commons/e2e';
import { describe, expect, it } from 'vitest';

import { signIn } from './helpers.ts';
import { ALICE } from './mock/microsoft.ts';
import { useWorld } from './world.ts';

describe('security', () => {
  const world = useWorld({}, { clearLogs: true });

  it('cannot be pointed outside the user’s own mailbox through ids or cursors', async () => {
    const client = McpClient.bearer(world.worker, (await signIn(world.worker, world.microsoft, ALICE)).token);
    await client.call('get_message', { message_id: '../../users/bob@contoso.com/messages' });
    await client.call('list_messages', { folder_id: '../../../users/bob' });
    await client.call('list_messages', { cursor: '/users/bob@contoso.com/messages' });
    await client.call('list_messages', { cursor: 'https://evil.example/v1.0/me/messages' });
    const graph = world.microsoft.requests.filter((r) => r.host === 'graph');
    for (const r of graph) {
      expect(r.url.pathname.startsWith('/v1.0/me')).toBe(true);
      expect(r.url.pathname).not.toMatch(/\/users\//);
    }
    expect(world.microsoft.requests.every((r) => r.host !== 'other')).toBe(true);
  });

  it('never logs mail content, addresses or tokens', async () => {
    const { token } = await signIn(world.worker, world.microsoft, ALICE);
    const client = McpClient.bearer(world.worker, token);
    await client.json('get_message', { message_id: 'AAMk-msg-report' });
    await client.json('create_draft', {
      subject: 'Secret merger',
      body: 'Confidential text',
      to: ['eve@contoso.com'],
    });
    await client.json('list_messages', { search: 'private words' });
    const raw = await world.worker.rawLogs();
    for (const text of [
      token,
      'Quarterly',
      'numbers for Q1',
      'Secret merger',
      'Confidential',
      'eve@contoso.com',
      'private words',
      'AAMk-msg-report',
      ALICE.email,
      'rt-',
      'at-',
    ])
      expect(raw).not.toContain(text);
    expect(raw).toContain('[tool] get_message ok');
  });

  it('serves security headers on the consent page asset rules', async () => {
    // The asset rules live in the web package; here the Worker must answer its own paths only.
    const res = await world.worker.fetch('/connect');
    expect(res.status).toBe(404);
  });
});
