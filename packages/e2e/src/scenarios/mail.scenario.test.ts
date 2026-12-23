import { McpClient } from '@mcp-commons/e2e';
import { beforeAll, describe, expect, it } from 'vitest';

import { expectedResponse } from './golden.ts';
import { json, text } from './helpers.ts';
import { useScenario } from './world.ts';

// Reading and searching mail against the mock Graph. Write workflows are covered by the e2e suite.
describe('mail', () => {
  const s = useScenario();
  let alice: McpClient;

  beforeAll(async () => {
    alice = McpClient.bearer(s.worker, await s.tokenFor('alice@contoso.com'));
  });

  it('list_messages lists the inbox, newest first', async () => {
    expectedResponse('mail/list_messages', await json(alice, 'list_messages'));
  });

  it('list_messages filters to unread only', async () => {
    expectedResponse('mail/list_messages.unread', await json(alice, 'list_messages', { unread_only: true }));
  });

  it('list_messages reads a different folder', async () => {
    expectedResponse(
      'mail/list_messages.sent',
      await json(alice, 'list_messages', { folder_id: 'sentitems' }),
    );
  });

  it('get_message returns the full body and attachment list', async () => {
    expectedResponse('mail/get_message', await json(alice, 'get_message', { message_id: 'AAMk-msg-report' }));
  });

  it('get_message returns the HTML body as text', async () => {
    expectedResponse(
      'mail/get_message.html',
      await json(alice, 'get_message', { message_id: 'AAMk-msg-lunch' }),
    );
  });

  it('read_attachment returns the attachment content', async () => {
    expectedResponse(
      'mail/read_attachment',
      await text(alice, 'read_attachment', { message_id: 'AAMk-msg-report', attachment_id: 'att-csv' }),
    );
  });

  it('create_draft saves a draft and returns its id', async () => {
    const draft = await json<{ id: string; subject: string }>(alice, 'create_draft', {
      to: ['bob@contoso.com'],
      subject: 'Scenario test',
      body: 'Hello from the scenario test.',
    });
    expect(draft.id).toMatch(/^AAMk-draft-/);
    expect(draft.subject).toBe('Scenario test');
  });

  it('create_reply_draft replies to the sender', async () => {
    const reply = await json<{ id: string; subject: string }>(alice, 'create_reply_draft', {
      message_id: 'AAMk-msg-report',
      comment: 'Thanks, received.',
    });
    expect(reply.subject).toBe('RE: Quarterly report');
  });
});
