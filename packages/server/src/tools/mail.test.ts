import { describe, expect, it } from 'vitest';

import { callTool, setup, toolError, toolJson } from '../app-test-utils.ts';
import { graphError, type RecordedCall } from '../test-utils.ts';
import { ToolName } from './names.ts';

const MESSAGE = {
  id: 'msg-1',
  subject: 'Quarterly report',
  from: { emailAddress: { name: 'Bob Builder', address: 'bob@example.com' } },
  sender: { emailAddress: { name: 'Bob Builder', address: 'bob@example.com' } },
  toRecipients: [{ emailAddress: { name: 'ann@example.com', address: 'ann@example.com' } }],
  ccRecipients: [],
  receivedDateTime: '2025-03-04T09:00:00Z',
  isRead: false,
  isDraft: false,
  hasAttachments: true,
  importance: 'high',
  flag: { flagStatus: 'flagged' },
  categories: ['Work'],
  bodyPreview: '  Hi Ann, the numbers…  ',
  conversationId: 'conv-1',
  parentFolderId: 'folder-inbox',
  webLink: 'https://outlook.office365.com/owa/?ItemID=msg-1',
  body: { contentType: 'text', content: 'Hi Ann,\r\n\r\n\r\n\r\nthe numbers are in.   \r\nBob' },
};

/** Routes Graph calls by method and path; the path is decoded, ids included. */
function graph(routes: Record<string, (call: RecordedCall) => unknown>) {
  return (call: RecordedCall) => {
    const key = `${call.method} ${decodeURIComponent(call.url.pathname.replace('/v1.0', ''))}`;
    const route = routes[key];
    if (!route) return graphError(404, 'ErrorItemNotFound', `no route ${key}`);
    return route(call);
  };
}

const query = (call: RecordedCall | undefined) => Object.fromEntries(call?.url.searchParams ?? []);

describe('list_mail_folders', () => {
  it('lists top-level folders with counts, and subfolders of a parent', async () => {
    const { app, microsoft } = setup(
      graph({
        'GET /me/mailFolders': () => ({
          value: [
            { id: 'f1', displayName: 'Inbox', unreadItemCount: 3, totalItemCount: 10, childFolderCount: 2 },
            { id: 'f2', displayName: 'Drafts', unreadItemCount: 0, totalItemCount: 1, childFolderCount: 0 },
          ],
        }),
        'GET /me/mailFolders/f1/childFolders': () => ({ value: [{ id: 'f3', displayName: 'Projects' }] }),
      }),
    );
    expect(await toolJson(app, ToolName.ListMailFolders)).toEqual({
      total: 2,
      count: 2,
      folders: [
        { id: 'f1', name: 'Inbox', unread: 3, total: 10, child_folder_count: 2 },
        { id: 'f2', name: 'Drafts', unread: 0, total: 1 },
      ],
    });
    expect(await toolJson(app, ToolName.ListMailFolders, { parent_id: 'f1' })).toEqual({
      total: 1,
      count: 1,
      folders: [{ id: 'f3', name: 'Projects' }],
    });
    expect(microsoft.graphCalls().every((c) => c.method === 'GET')).toBe(true);
  });
});

describe('list_messages', () => {
  const list = (extra: object = {}) =>
    setup(
      graph({
        'GET /me/mailFolders/inbox/messages': () => ({ value: [MESSAGE], ...extra }),
        'GET /me/messages': () => ({ value: [] }),
        'GET /me/mailFolders/f 1/messages': () => ({ value: [] }),
      }),
    );

  it('summarizes messages of the inbox, newest first', async () => {
    const { app, microsoft } = list();
    expect(await toolJson(app, ToolName.ListMessages)).toEqual({
      total: 1,
      count: 1,
      messages: [
        {
          id: 'msg-1',
          subject: 'Quarterly report',
          from: 'Bob Builder <bob@example.com>',
          to: ['ann@example.com'],
          received: '2025-03-04T09:00:00Z',
          unread: true,
          attachments: true,
          importance: 'high',
          flag: 'flagged',
          preview: 'Hi Ann, the numbers…',
          conversation_id: 'conv-1',
        },
      ],
    });
    expect(query(microsoft.graphCalls()[0])).toMatchObject({
      $orderby: 'receivedDateTime desc',
      $filter: 'receivedDateTime ge 1900-01-01T00:00:00Z',
      $top: '25',
    });
  });

  it('turns the filters into OData, escaping quotes, with the date first', async () => {
    const { app, microsoft } = list();
    await toolJson(app, ToolName.ListMessages, {
      folder_id: 'all',
      from: "o'brien@example.com",
      unread_only: true,
      since: '2025-03-01',
      until: '2025-03-08T00:00:00+01:00',
      limit: 5,
    });
    const call = microsoft.graphCalls()[0];
    expect(call?.url.pathname).toBe('/v1.0/me/messages');
    expect(query(call).$filter).toBe(
      'receivedDateTime ge 2025-03-01T00:00:00.000Z and receivedDateTime lt 2025-03-07T23:00:00.000Z and ' +
        "isRead eq false and from/emailAddress/address eq 'o''brien@example.com'",
    );
  });

  it('searches with KQL, folding the other criteria in, without ordering', async () => {
    const { app, microsoft } = list();
    await toolJson(app, ToolName.ListMessages, {
      search: 'budget "Q1"',
      from: 'bob@example.com',
      since: '2025-01-01',
    });
    const call = microsoft.graphCalls()[0];
    expect(query(call).$search).toBe('"budget \\"Q1\\" from:\\"bob@example.com\\" received>=2025-01-01"');
    expect(query(call).$orderby).toBeUndefined();
    expect(call?.headers.get('ConsistencyLevel')).toBe('eventual');
  });

  it('refuses search with unread_only, which Graph cannot combine', async () => {
    const { app, microsoft } = list();
    expect(await toolError(app, ToolName.ListMessages, { search: 'x', unread_only: true })).toMatch(
      /cannot be combined/,
    );
    expect(microsoft.graphCalls()).toHaveLength(0);
  });

  it('encodes a folder id into one segment', async () => {
    const { app, microsoft } = list();
    await toolJson(app, ToolName.ListMessages, { folder_id: 'f 1' });
    expect(microsoft.graphCalls()[0]?.url.pathname).toBe('/v1.0/me/mailFolders/f%201/messages');
  });

  it('pages with an opaque cursor, and follows only cursors of message lists', async () => {
    const next = 'https://graph.microsoft.com/v1.0/me/mailFolders/inbox/messages?%24top=25&%24skip=25';
    const { app, microsoft } = list({ '@odata.nextLink': next });
    const first = await toolJson<{ next_cursor: string }>(app, ToolName.ListMessages);
    expect(first.next_cursor).toBe('/me/mailFolders/inbox/messages?%24top=25&%24skip=25');

    await toolJson(app, ToolName.ListMessages, { cursor: first.next_cursor });
    expect(query(microsoft.graphCalls()[1])).toEqual({ $top: '25', $skip: '25' });

    for (const cursor of [
      '/me/events?x=1',
      '/users/x/messages',
      'https://evil.example/me/messages',
      '//evil/me/messages',
    ])
      expect(await toolError(app, ToolName.ListMessages, { cursor })).toMatch(/does not belong/);
    expect(microsoft.graphCalls()).toHaveLength(2);
  });

  it('rejects dates it cannot read', async () => {
    const { body } = await callTool(setup().app, ToolName.ListMessages, { since: 'yesterday' });
    expect(body.result?.isError).toBe(true);
  });
});

describe('get_message', () => {
  const routes = {
    'GET /me/messages/msg-1': () => MESSAGE,
    'GET /me/messages/msg-1/attachments': () => ({
      value: [
        {
          '@odata.type': '#microsoft.graph.fileAttachment',
          id: 'a1',
          name: 'report.pdf',
          contentType: 'application/pdf',
          size: 1234,
          isInline: false,
        },
        {
          '@odata.type': '#microsoft.graph.itemAttachment',
          id: 'a2',
          name: 'Fwd',
          size: 10,
          isInline: false,
        },
        {
          '@odata.type': '#microsoft.graph.referenceAttachment',
          id: 'a3',
          name: 'Doc',
          contentType: null,
          size: 1,
          isInline: true,
        },
      ],
    }),
  };

  it('reads headers, attachments and the body as tidy text, without marking it read', async () => {
    const { app, microsoft } = setup(graph(routes));
    const message = await toolJson(app, ToolName.GetMessage, { message_id: 'msg-1' });
    expect(message).toMatchObject({
      id: 'msg-1',
      from: 'Bob Builder <bob@example.com>',
      to: ['ann@example.com'],
      unread: true,
      categories: ['Work'],
      folder_id: 'folder-inbox',
      body_format: 'text',
      body: 'Hi Ann,\n\nthe numbers are in.\nBob',
      body_chars: 32,
      attachments: [
        { id: 'a1', name: 'report.pdf', kind: 'file', content_type: 'application/pdf', size_bytes: 1234 },
        { id: 'a2', name: 'Fwd', kind: 'item', size_bytes: 10 },
        { id: 'a3', name: 'Doc', kind: 'link', size_bytes: 1, inline: true },
      ],
    });
    expect(message).not.toHaveProperty('sender');
    expect(message).not.toHaveProperty('next_offset');
    expect(microsoft.graphCalls()[0]?.headers.get('Prefer')).toBe('outlook.body-content-type="text"');
    expect(microsoft.graphCalls().every((c) => c.method === 'GET')).toBe(true);
  });

  it('shows who sent on behalf of someone else, and pages a long body', async () => {
    const long = {
      ...MESSAGE,
      hasAttachments: false,
      sender: { emailAddress: { address: 'assistant@example.com' } },
      body: { content: 'x'.repeat(1200) },
    };
    const { app } = setup(graph({ 'GET /me/messages/msg-1': () => long }));
    const first = await toolJson(app, ToolName.GetMessage, { message_id: 'msg-1', max_chars: 1000 });
    expect(first).toMatchObject({ sender: 'assistant@example.com', next_offset: 1000, body_chars: 1200 });
    expect(first).not.toHaveProperty('attachments');
    const rest = await toolJson(app, ToolName.GetMessage, { message_id: 'msg-1', offset: 1000 });
    expect(rest.body).toHaveLength(200);
  });

  it('returns the original html when asked', async () => {
    const { app, microsoft } = setup(
      graph({
        'GET /me/messages/msg-1': () => ({
          ...MESSAGE,
          hasAttachments: false,
          body: { content: '<p>Hi</p>\n\n\n' },
        }),
      }),
    );
    expect(await toolJson(app, ToolName.GetMessage, { message_id: 'msg-1', format: 'html' })).toMatchObject({
      body_format: 'html',
      body: '<p>Hi</p>\n\n\n',
    });
    expect(microsoft.graphCalls()[0]?.headers.get('Prefer')).toBe('outlook.body-content-type="html"');
  });

  it('copes with a message without subject, body or sender', async () => {
    const { app } = setup(graph({ 'GET /me/messages/m': () => ({ id: 'm' }) }));
    expect(await toolJson(app, ToolName.GetMessage, { message_id: 'm' })).toEqual({
      id: 'm',
      subject: '(no subject)',
      body_format: 'text',
      body_chars: 0,
    });
  });

  it('refuses dot-segment ids', async () => {
    const { app, microsoft } = setup();
    const { body } = await callTool(app, ToolName.GetMessage, { message_id: '..' });
    expect(body.result?.isError).toBe(true);
    expect(microsoft.calls).toHaveLength(0);
  });
});

describe('read_attachment', () => {
  const PATH = 'GET /me/messages/msg-1/attachments/a1';
  const file =
    (name: string, contentType: string | null, size = 5) =>
    () => ({
      '@odata.type': '#microsoft.graph.fileAttachment',
      id: 'a1',
      name,
      contentType,
      size,
    });
  const bytes =
    (data: string | Uint8Array, type = 'application/octet-stream') =>
    () =>
      new Response(data, { headers: { 'Content-Type': type } });

  it('returns a text file as text, paged', async () => {
    const { app, logs } = setup(
      graph({ [PATH]: file('notes.txt', 'text/plain'), [`${PATH}/$value`]: bytes('hello world') }),
    );
    expect(
      await toolJson(app, ToolName.ReadAttachment, { message_id: 'msg-1', attachment_id: 'a1' }),
    ).toEqual({
      name: 'notes.txt',
      content_type: 'text/plain',
      size_bytes: 11,
      text: 'hello world',
      total_chars: 11,
    });
    expect(logs.join('\n')).not.toContain('notes.txt');
  });

  it('reads HTML files as text and goes by the extension when the type says nothing', async () => {
    const { app } = setup(
      graph({
        [PATH]: file('page.htm', 'application/octet-stream'),
        [`${PATH}/$value`]: bytes('<p>Hi &amp; bye</p>'),
      }),
    );
    expect(
      await toolJson(app, ToolName.ReadAttachment, { message_id: 'msg-1', attachment_id: 'a1' }),
    ).toMatchObject({
      content_type: 'text/html',
      text: 'Hi & bye',
    });
  });

  it('returns an image as an image block', async () => {
    const png = new Uint8Array([137, 80, 78, 71]);
    const { app } = setup(
      graph({ [PATH]: file('photo.png', 'image/png'), [`${PATH}/$value`]: bytes(png, 'image/png') }),
    );
    const { body } = await callTool(app, ToolName.ReadAttachment, {
      message_id: 'msg-1',
      attachment_id: 'a1',
    });
    expect(body.result?.content?.[0]).toEqual({ type: 'image', data: 'iVBORw==', mimeType: 'image/png' });
    expect(JSON.parse(body.result?.content?.[1]?.text ?? '')).toMatchObject({
      name: 'photo.png',
      size_bytes: 4,
    });
  });

  it('embeds other files as a resource', async () => {
    const { app } = setup(graph({ [PATH]: file('report.pdf', null), [`${PATH}/$value`]: bytes('%PDF') }));
    const { body } = await callTool(app, ToolName.ReadAttachment, {
      message_id: 'msg-1',
      attachment_id: 'a1',
    });
    expect(body.result?.content?.[0]).toMatchObject({
      type: 'resource',
      resource: { uri: 'outlook-attachment:///report.pdf', mimeType: 'application/pdf', blob: 'JVBERg==' },
    });
  });

  it('falls back to octet-stream for an unknown file without a type', async () => {
    const { app } = setup(graph({ [PATH]: file('blob', null), [`${PATH}/$value`]: bytes('x', '') }));
    const { body } = await callTool(app, ToolName.ReadAttachment, {
      message_id: 'msg-1',
      attachment_id: 'a1',
    });
    expect(body.result?.content?.[0]).toMatchObject({ resource: { mimeType: 'application/octet-stream' } });
  });

  it('refuses a file over 10 MB without downloading it', async () => {
    const { app, microsoft } = setup(graph({ [PATH]: file('big.zip', 'application/zip', 20_000_000) }));
    expect(
      await toolError(app, ToolName.ReadAttachment, { message_id: 'msg-1', attachment_id: 'a1' }),
    ).toMatch(/not read/);
    expect(microsoft.graphCalls()).toHaveLength(1);
  });

  it('reads an attached email as headers and text', async () => {
    const item = { '@odata.type': '#microsoft.graph.itemAttachment', id: 'a1', name: 'Fwd: hi' };
    const { app, microsoft } = setup(
      graph({
        [PATH]: (call) =>
          call.url.searchParams.has('$expand')
            ? {
                ...item,
                item: {
                  ...MESSAGE,
                  body: {
                    contentType: 'html',
                    content: '<div>Inner <b>text</b></div><br><a href="https://x.example">link</a>',
                  },
                },
              }
            : item,
      }),
    );
    expect(
      await toolJson(app, ToolName.ReadAttachment, { message_id: 'msg-1', attachment_id: 'a1' }),
    ).toMatchObject({
      name: 'Fwd: hi',
      kind: 'item',
      subject: 'Quarterly report',
      from: 'Bob Builder <bob@example.com>',
      body: 'Inner text\n\nlink (https://x.example)',
    });
    expect(query(microsoft.graphCalls()[1]).$expand).toBe('microsoft.graph.itemattachment/item');
  });

  it('reads an attached item with a text body, or none', async () => {
    const item = { '@odata.type': '#microsoft.graph.itemAttachment', id: 'a1' };
    const { app } = setup(
      graph({
        [PATH]: (call) =>
          call.url.searchParams.has('$expand')
            ? { ...item, item: { body: { contentType: 'text', content: 'plain\r\n' } } }
            : item,
      }),
    );
    expect(
      await toolJson(app, ToolName.ReadAttachment, { message_id: 'msg-1', attachment_id: 'a1' }),
    ).toEqual({
      name: 'attachment',
      kind: 'item',
      body: 'plain',
      body_chars: 5,
    });
    const empty = setup(graph({ [PATH]: () => item }));
    expect(
      await toolJson(empty.app, ToolName.ReadAttachment, { message_id: 'msg-1', attachment_id: 'a1' }),
    ).toMatchObject({ body_chars: 0 });
  });

  it('explains a link to a cloud file', async () => {
    const { app } = setup(
      graph({
        [PATH]: () => ({ '@odata.type': '#microsoft.graph.referenceAttachment', id: 'a1', name: 'Plan' }),
      }),
    );
    expect(
      await toolJson(app, ToolName.ReadAttachment, { message_id: 'msg-1', attachment_id: 'a1' }),
    ).toMatchObject({
      kind: 'link',
      note: expect.stringMatching(/OneDrive/) as unknown,
    });
  });
});

describe('writing mail', () => {
  const draft = (call: RecordedCall) => ({
    id: 'draft-1',
    webLink: 'https://outlook/draft-1',
    ...(call.body as object),
  });

  it('creates a draft with parsed recipients, without sending it', async () => {
    const { app, microsoft } = setup(graph({ 'POST /me/messages': draft }));
    const result = await toolJson(app, ToolName.CreateDraft, {
      subject: 'Hello',
      body: '<b>Hi</b>',
      body_type: 'html',
      to: ['Bob Builder <bob@example.com>', 'carol@example.com'],
      cc: ['"Dan, D." <dan@example.com>'],
      importance: 'high',
    });
    expect(microsoft.graphCalls()[0]?.body).toEqual({
      subject: 'Hello',
      body: { contentType: 'HTML', content: '<b>Hi</b>' },
      toRecipients: [
        { emailAddress: { address: 'bob@example.com', name: 'Bob Builder' } },
        { emailAddress: { address: 'carol@example.com' } },
      ],
      ccRecipients: [{ emailAddress: { address: 'dan@example.com', name: 'Dan, D.' } }],
      importance: 'high',
    });
    expect(result).toMatchObject({
      id: 'draft-1',
      to: ['Bob Builder <bob@example.com>', 'carol@example.com'],
      cc: ['Dan, D. <dan@example.com>'],
      web_link: 'https://outlook/draft-1',
      note: expect.stringMatching(/not sent/) as unknown,
    });
    expect(microsoft.graphCalls().some((c) => c.url.pathname.endsWith('/send'))).toBe(false);
  });

  it('creates a draft without recipients, as plain text', async () => {
    const { app, microsoft } = setup(graph({ 'POST /me/messages': draft }));
    await toolJson(app, ToolName.CreateDraft, { subject: 'Note', body: 'text' });
    expect(microsoft.graphCalls()[0]?.body).toEqual({
      subject: 'Note',
      body: { contentType: 'Text', content: 'text' },
    });
  });

  it('rejects recipients that are not addresses', async () => {
    const { app, microsoft } = setup();
    const { body } = await callTool(app, ToolName.CreateDraft, { subject: 's', body: 'b', to: ['Bob'] });
    expect(body.result?.isError).toBe(true);
    expect(microsoft.calls).toHaveLength(0);
  });

  it.each([
    [false, 'createReply'],
    [true, 'createReplyAll'],
  ])('drafts a reply (reply_all %s)', async (replyAll, action) => {
    const { app, microsoft } = setup(
      graph({ [`POST /me/messages/msg-1/${action}`]: () => ({ id: 'reply-1', subject: 'RE: x' }) }),
    );
    expect(
      await toolJson(app, ToolName.CreateReplyDraft, {
        message_id: 'msg-1',
        comment: 'Thanks!',
        reply_all: replyAll,
      }),
    ).toMatchObject({
      id: 'reply-1',
      subject: 'RE: x',
    });
    expect(microsoft.graphCalls()[0]?.body).toEqual({ comment: 'Thanks!' });
  });

  it('drafts a forward', async () => {
    const { app, microsoft } = setup(
      graph({ 'POST /me/messages/msg-1/createForward': () => ({ id: 'fwd-1' }) }),
    );
    await toolJson(app, ToolName.CreateForwardDraft, { message_id: 'msg-1', to: ['eve@example.com'] });
    expect(microsoft.graphCalls()[0]?.body).toEqual({
      comment: '',
      toRecipients: [{ emailAddress: { address: 'eve@example.com' } }],
    });
  });

  it('updates only the fields given, and refuses an empty update', async () => {
    const { app, microsoft } = setup(graph({ 'PATCH /me/messages/draft-1': draft }));
    await toolJson(app, ToolName.UpdateDraft, { draft_id: 'draft-1', subject: 'New' });
    expect(microsoft.graphCalls()[0]?.body).toEqual({ subject: 'New' });
    await toolJson(app, ToolName.UpdateDraft, { draft_id: 'draft-1', bcc: [] });
    expect(microsoft.graphCalls()[1]?.body).toEqual({ bccRecipients: [] });
    expect(await toolError(app, ToolName.UpdateDraft, { draft_id: 'draft-1' })).toMatch(/Nothing to change/);
  });

  it('sends a draft', async () => {
    const { app, microsoft } = setup(graph({ 'POST /me/messages/draft-1/send': () => undefined }));
    expect(await toolJson(app, ToolName.SendDraft, { draft_id: 'draft-1' })).toEqual({
      sent: true,
      note: 'The message was sent.',
    });
    expect(microsoft.graphCalls()[0]?.body).toBeUndefined();
  });

  it('sends a new message, keeping a copy', async () => {
    const { app, microsoft } = setup(graph({ 'POST /me/sendMail': () => undefined }));
    await toolJson(app, ToolName.SendMessage, { subject: 'Hi', body: 'Hello', to: ['bob@example.com'] });
    expect(microsoft.graphCalls()[0]?.body).toEqual({
      message: {
        subject: 'Hi',
        body: { contentType: 'Text', content: 'Hello' },
        toRecipients: [{ emailAddress: { address: 'bob@example.com' } }],
      },
      saveToSentItems: true,
    });
  });

  it('needs a recipient to send', async () => {
    const { body } = await callTool(setup().app, ToolName.SendMessage, { subject: 'Hi', body: 'x', to: [] });
    expect(body.result?.isError).toBe(true);
  });
});

describe('organizing mail', () => {
  it('marks read, flags and categorizes', async () => {
    const { app, microsoft } = setup(
      graph({ 'PATCH /me/messages/msg-1': () => ({ ...MESSAGE, isRead: true }) }),
    );
    const result = await toolJson(app, ToolName.UpdateMessage, {
      message_id: 'msg-1',
      is_read: true,
      flag: 'complete',
      categories: ['A'],
      importance: 'low',
    });
    expect(microsoft.graphCalls()[0]?.body).toEqual({
      isRead: true,
      flag: { flagStatus: 'complete' },
      categories: ['A'],
      importance: 'low',
    });
    expect(result).not.toHaveProperty('unread');
  });

  it('clears categories with an empty list, and refuses an empty update', async () => {
    const { app, microsoft } = setup(graph({ 'PATCH /me/messages/msg-1': () => MESSAGE }));
    await toolJson(app, ToolName.UpdateMessage, { message_id: 'msg-1', categories: [] });
    expect(microsoft.graphCalls()[0]?.body).toEqual({ categories: [] });
    expect(await toolError(app, ToolName.UpdateMessage, { message_id: 'msg-1' })).toMatch(
      /Nothing to change/,
    );
  });

  it('moves a message and returns its new id', async () => {
    const { app, microsoft } = setup(
      graph({ 'POST /me/messages/msg-1/move': () => ({ id: 'msg-new', parentFolderId: 'arch' }) }),
    );
    expect(
      await toolJson(app, ToolName.MoveMessage, { message_id: 'msg-1', destination_id: 'archive' }),
    ).toEqual({ id: 'msg-new', folder_id: 'arch' });
    expect(microsoft.graphCalls()[0]?.body).toEqual({ destinationId: 'archive' });
  });

  it('deletes by moving to Deleted Items, never for good', async () => {
    const { app, microsoft } = setup(graph({ 'POST /me/messages/msg-1/move': () => ({ id: 'msg-del' }) }));
    expect(await toolJson(app, ToolName.DeleteMessage, { message_id: 'msg-1' })).toMatchObject({
      deleted: true,
    });
    expect(microsoft.graphCalls()[0]?.body).toEqual({ destinationId: 'deleteditems' });
    expect(microsoft.graphCalls().some((c) => c.method === 'DELETE')).toBe(false);
  });
});

describe('privacy of mail in logs', () => {
  it('never logs subjects, addresses, bodies or ids', async () => {
    const { app, logs } = setup(
      graph({
        'GET /me/messages/msg-1': () => ({ ...MESSAGE, hasAttachments: false }),
        'POST /me/sendMail': () => undefined,
      }),
    );
    await toolJson(app, ToolName.GetMessage, { message_id: 'msg-1' });
    await toolJson(app, ToolName.SendMessage, {
      subject: 'Secret plan',
      body: 'Top secret',
      to: ['eve@example.com'],
    });
    const all = logs.join('\n');
    for (const text of [
      'Quarterly',
      'bob@example.com',
      'numbers',
      'msg-1',
      'Secret plan',
      'Top secret',
      'eve@example.com',
    ])
      expect(all).not.toContain(text);
  });
});
