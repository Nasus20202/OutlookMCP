import { describe, expect, it, vi } from 'vitest';

import { callTool, rpc, setup, toolJson } from '../app-test-utils.ts';
import type { RecordedCall } from '../test-utils.ts';
import { ToolName } from './names.ts';

const params = (call: RecordedCall | undefined) => Object.fromEntries(call?.url.searchParams ?? []);

describe('list_messages edges', () => {
  it('summarizes a bare message and a draft', async () => {
    const { app } = setup(() => ({
      value: [
        { id: 'a' },
        { id: 'b', subject: 'S', isDraft: true, importance: 'normal', flag: { flagStatus: 'notFlagged' } },
      ],
    }));
    expect(await toolJson(app, ToolName.ListMessages)).toEqual({
      total: 2,
      count: 2,
      messages: [
        { id: 'a', subject: '(no subject)' },
        { id: 'b', subject: 'S', draft: true },
      ],
    });
  });

  it('folds `until` into a search', async () => {
    const { app, microsoft } = setup(() => ({ value: [] }));
    await toolJson(app, ToolName.ListMessages, { search: 'x', until: '2025-02-01' });
    expect(params(microsoft.graphCalls()[0]).$search).toBe('"x received<=2025-02-01"');
  });
});

describe('get_message edges', () => {
  it('shows a draft', async () => {
    const { app } = setup(() => ({ id: 'd', isDraft: true }));
    expect(await toolJson(app, ToolName.GetMessage, { message_id: 'd' })).toMatchObject({ draft: true });
  });
});

describe('read_attachment edges', () => {
  it('reads a file whose size Graph did not give', async () => {
    const { app } = setup((call) =>
      call.url.pathname.endsWith('$value')
        ? new Response('a,b', { headers: { 'Content-Type': 'application/octet-stream' } })
        : { '@odata.type': '#microsoft.graph.fileAttachment', id: 'x', name: 'data.csv' },
    );
    expect(
      await toolJson(app, ToolName.ReadAttachment, { message_id: 'm', attachment_id: 'x' }),
    ).toMatchObject({
      content_type: 'text/csv',
      text: 'a,b',
    });
  });
});

describe('delete_event edges', () => {
  it('cancels with an empty comment when none is given', async () => {
    const { app, microsoft } = setup((call) =>
      call.method === 'GET' ? { id: 'e', isOrganizer: true, attendees: [{}] } : undefined,
    );
    await toolJson(app, ToolName.DeleteEvent, { event_id: 'e' });
    expect(microsoft.graphCalls()[1]?.body).toEqual({ comment: '' });
  });
});

describe('register', () => {
  it('reports a transport failure to the model', async () => {
    const { app } = setup(() => Promise.reject(new Error('offline')));
    const { body } = await callTool(app, ToolName.GetProfile);
    expect(body.result).toMatchObject({
      isError: true,
      content: [{ text: 'Could not reach Microsoft Graph' }],
    });
  });

  it('warns about slow tools', async () => {
    let now = 0;
    const spy = vi.spyOn(Date, 'now').mockImplementation(() => (now += 3000));
    const { app, logs } = setup(() => ({ displayName: 'Ann' }));
    await rpc(app, 'tools/call', { name: ToolName.GetProfile, arguments: {} });
    spy.mockRestore();
    expect(logs.join('\n')).toContain('ok but slow');
  });
});
