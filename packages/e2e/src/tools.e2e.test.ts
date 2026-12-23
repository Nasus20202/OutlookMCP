import { McpClient, textOf, type ToolListing } from '@mcp-commons/e2e';
import { beforeEach, describe, expect, it } from 'vitest';

import { signIn } from './helpers.ts';
import { ALICE } from './mock/microsoft.ts';
import { useWorld } from './world.ts';

/** Every tool the server exposes, and the test below that covers it. A new tool fails until it is listed. */
const COVERED = [
  'get_profile',
  'list_mail_folders',
  'list_messages',
  'get_message',
  'read_attachment',
  'create_draft',
  'create_reply_draft',
  'create_forward_draft',
  'update_draft',
  'send_draft',
  'send_message',
  'update_message',
  'move_message',
  'delete_message',
  'list_calendars',
  'list_events',
  'get_event',
  'create_event',
  'update_event',
  'delete_event',
  'respond_to_event',
  'get_schedule',
  'list_contacts',
];

/** Tools that only reach Graph through endpoints the mock does not model; their unit tests cover them. */
const UNIT_TESTED_ONLY = new Set([
  'list_calendars',
  'update_event',
  'delete_event',
  'get_schedule',
  'list_contacts',
]);

describe('tools against the real Worker', () => {
  const world = useWorld();
  let client: McpClient;

  beforeEach(async () => {
    client = McpClient.bearer(world.worker, (await signIn(world.worker, world.microsoft, ALICE)).token);
  });

  it('lists exactly the covered tools, with annotations that match what they do', async () => {
    const tools: ToolListing[] = await client.listTools();
    expect(tools.map((t) => t.name).sort()).toEqual([...COVERED].sort());
    const destructive = tools
      .filter((t) => t.annotations?.destructiveHint)
      .map((t) => t.name)
      .sort();
    expect(destructive).toEqual(['delete_event', 'delete_message', 'send_draft', 'send_message']);
    for (const tool of tools) expect(tool.description?.length).toBeGreaterThan(40);
  });

  it('a model triages the inbox: lists, searches, reads a message and its attachment', async () => {
    const folders = await client.json<{ folders: { id: string; unread: number }[] }>('list_mail_folders');
    expect(folders.folders.find((f) => f.id === 'inbox')?.unread).toBe(1);

    const inbox = await client.json<{ messages: { id: string; subject: string; unread?: boolean }[] }>(
      'list_messages',
    );
    expect(inbox.messages.map((m) => m.subject)).toEqual(['Quarterly report', 'Lunch on Friday?']);

    const unread = await client.json<{ messages: unknown[] }>('list_messages', { unread_only: true });
    expect(unread.messages).toHaveLength(1);

    const found = await client.json<{ messages: { id: string }[] }>('list_messages', {
      search: 'lunch',
      folder_id: 'all',
    });
    expect(found.messages).toHaveLength(1);

    const report = inbox.messages[0]?.id ?? '';
    const message = await client.json<{ body: string; attachments: { id: string }[] }>('get_message', {
      message_id: report,
    });
    expect(message.body).toContain('numbers for Q1');
    const csv = await client.json<{ text: string }>('read_attachment', {
      message_id: report,
      attachment_id: message.attachments[0]?.id ?? '',
    });
    expect(csv.text).toContain('month,revenue');

    // Reading never marks anything as read.
    expect(world.microsoft.mailboxes.get(ALICE.email)?.messages[0]?.isRead).toBe(false);
  });

  it('reads an HTML message as text', async () => {
    const message = await client.json<{ body: string }>('get_message', { message_id: 'AAMk-msg-lunch' });
    expect(message.body).toBe('Shall we have lunch on Friday?');
  });

  it('drafts, edits and sends a reply, and a forward', async () => {
    const reply = await client.json<{ id: string; subject: string; to: string[] }>('create_reply_draft', {
      message_id: 'AAMk-msg-report',
      comment: 'Thanks Bob!',
    });
    expect(reply).toMatchObject({ subject: 'RE: Quarterly report', to: ['bob@contoso.com'] });
    await client.json('update_draft', { draft_id: reply.id, subject: 'RE: Q1 numbers' });
    expect(await client.json('send_draft', { draft_id: reply.id })).toMatchObject({ sent: true });

    const forward = await client.json<{ subject: string }>('create_forward_draft', {
      message_id: 'AAMk-msg-report',
      to: ['dana@contoso.com'],
    });
    expect(forward.subject).toBe('FW: Quarterly report');

    const sent = world.microsoft.mailboxes.get(ALICE.email)?.sent ?? [];
    expect(sent.map((m) => m.subject)).toEqual(['RE: Q1 numbers']);
  });

  it('creates a draft and sends a message', async () => {
    const draft = await client.json<{ id: string; note: string }>('create_draft', {
      subject: 'Hi',
      body: 'Hello',
      to: ['x@contoso.com'],
    });
    expect(draft.note).toMatch(/not sent/);
    await client.json('send_message', { subject: 'Now', body: 'Sent', to: ['y@contoso.com'] });
    expect(world.microsoft.mailboxes.get(ALICE.email)?.sent.map((m) => m.to)).toEqual([['y@contoso.com']]);
  });

  it('organizes: marks read, moves, deletes into Deleted Items', async () => {
    await client.json('update_message', {
      message_id: 'AAMk-msg-report',
      is_read: true,
      categories: ['Finance'],
    });
    const moved = await client.json<{ id: string; folder_id: string }>('move_message', {
      message_id: 'AAMk-msg-lunch',
      destination_id: 'archive',
    });
    expect(moved.folder_id).toBe('archive');
    await client.json('delete_message', { message_id: 'AAMk-msg-report' });
    const box = world.microsoft.mailboxes.get(ALICE.email);
    expect(box?.messages.find((m) => m.subject === 'Quarterly report')).toMatchObject({
      isRead: true,
      folder: 'deleteditems',
      categories: ['Finance'],
    });
  });

  it('works the calendar: lists, reads, creates and answers', async () => {
    const events = await client.json<{ events: { id: string; subject: string; organizer: string }[] }>(
      'list_events',
      {
        start: '2025-03-04',
        end: '2025-03-05',
      },
    );
    expect(events.events).toEqual([
      expect.objectContaining({
        subject: 'Standup',
        organizer: 'bob@contoso.com',
        start: '2025-03-04T09:00:00',
      }),
    ]);
    const event = await client.json<{ attendees: unknown[] }>('get_event', { event_id: 'AAMk-ev-standup' });
    expect(event.attendees).toHaveLength(1);

    const created = await client.json<{ id: string; organizer: string }>('create_event', {
      subject: 'Review',
      start: '2025-03-05T10:00:00Z',
      end: '2025-03-05T11:00:00Z',
      attendees: ['bob@contoso.com'],
    });
    expect(created.organizer).toBe('me');

    expect(
      await client.json('respond_to_event', { event_id: 'AAMk-ev-standup', response: 'tentative' }),
    ).toMatchObject({ response: 'tentative' });
    expect(world.microsoft.mailboxes.get(ALICE.email)?.events[0]?.response).toBe('tentativelyAccepted');
  });

  it('reports Graph errors to the model', async () => {
    const result = await client.call('get_message', { message_id: 'missing' });
    expect(result.isError).toBe(true);
    expect(textOf(result)).toMatch(/ErrorItemNotFound/);
  });

  it('only ever calls Graph under /me', async () => {
    await client.json('list_messages');
    await client.json('get_profile');
    const graph = world.microsoft.requests.filter((r) => r.host === 'graph');
    expect(graph.length).toBeGreaterThan(0);
    expect(graph.every((r) => r.path === '/me' || r.path.startsWith('/me/'))).toBe(true);
  });

  it.each([...UNIT_TESTED_ONLY])('%s is covered by unit tests', (name) => {
    expect(COVERED).toContain(name);
  });
});
