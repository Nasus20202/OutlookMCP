import { McpClient } from '@mcp-commons/e2e';
import { beforeAll, describe, expect, it } from 'vitest';

import { expectedResponse } from './golden.ts';
import { json } from './helpers.ts';
import { useScenario } from './world.ts';

// Calendar reads against the mock Graph. Write workflows are covered by the e2e suite.
describe('calendar', () => {
  const s = useScenario();
  let alice: McpClient;

  beforeAll(async () => {
    alice = McpClient.bearer(s.worker, await s.tokenFor('alice@contoso.com'));
  });

  it('list_events lists events in a time range', async () => {
    expectedResponse(
      'calendar/list_events',
      await json(alice, 'list_events', {
        start: '2025-03-01T00:00:00Z',
        end: '2025-03-31T23:59:59Z',
      }),
    );
  });

  it('list_events returns empty for a range with no events', async () => {
    expectedResponse(
      'calendar/list_events.empty',
      await json(alice, 'list_events', {
        start: '2025-04-01T00:00:00Z',
        end: '2025-04-30T23:59:59Z',
      }),
    );
  });

  it('get_event returns a single event with attendees', async () => {
    expectedResponse('calendar/get_event', await json(alice, 'get_event', { event_id: 'AAMk-ev-standup' }));
  });

  it('create_event creates an event and returns its id', async () => {
    const created = await json<{ id: string; subject: string }>(alice, 'create_event', {
      subject: 'Scenario meeting',
      start: '2025-03-10T14:00:00Z',
      end: '2025-03-10T15:00:00Z',
      location: 'Room 42',
      attendees: ['bob@contoso.com'],
    });
    expect(created.id).toMatch(/^AAMk-ev-/);
    expect(created.subject).toBe('Scenario meeting');
  });
});
