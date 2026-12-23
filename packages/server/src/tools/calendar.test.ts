import { describe, expect, it } from 'vitest';

import { callTool, setup, toolError, toolJson } from '../app-test-utils.ts';
import { graphError, type RecordedCall } from '../test-utils.ts';
import { ToolName } from './names.ts';

function graph(routes: Record<string, (call: RecordedCall) => unknown>) {
  return (call: RecordedCall) => {
    const key = `${call.method} ${decodeURIComponent(call.url.pathname.replace('/v1.0', ''))}`;
    const route = routes[key];
    return route ? route(call) : graphError(404, 'ErrorItemNotFound', `no route ${key}`);
  };
}

const query = (call: RecordedCall | undefined) => Object.fromEntries(call?.url.searchParams ?? []);

const EVENT = {
  id: 'ev-1',
  subject: 'Standup',
  start: { dateTime: '2025-03-04T09:00:00.0000000', timeZone: 'Europe/Warsaw' },
  end: { dateTime: '2025-03-04T09:15:00.0000000', timeZone: 'Europe/Warsaw' },
  isAllDay: false,
  location: { displayName: 'Room 1' },
  organizer: { emailAddress: { name: 'Bob', address: 'bob@example.com' } },
  isOrganizer: false,
  responseStatus: { response: 'accepted' },
  showAs: 'busy',
  isCancelled: false,
  onlineMeeting: { joinUrl: 'https://teams.example/join' },
  type: 'occurrence',
  seriesMasterId: 'series-1',
  categories: [],
  bodyPreview: ' Daily ',
};

describe('list_calendars', () => {
  it('lists calendars with their flags', async () => {
    const { app } = setup(
      graph({
        'GET /me/calendars': () => ({
          value: [
            {
              id: 'c1',
              name: 'Calendar',
              isDefaultCalendar: true,
              canEdit: true,
              owner: { address: 'ann@example.com' },
            },
            { id: 'c2', name: 'Team', isDefaultCalendar: false, canEdit: false },
          ],
        }),
      }),
    );
    expect(await toolJson(app, ToolName.ListCalendars)).toEqual({
      total: 2,
      count: 2,
      calendars: [
        { id: 'c1', name: 'Calendar', default: true, owner: 'ann@example.com' },
        { id: 'c2', name: 'Team', read_only: true },
      ],
    });
  });
});

describe('list_events', () => {
  it('reads the calendar view in the asked time zone, recurring meetings expanded', async () => {
    const { app, microsoft } = setup(
      graph({
        'GET /me/calendarView': () => ({
          value: [
            EVENT,
            {
              ...EVENT,
              id: 'ev-2',
              isOrganizer: true,
              type: 'singleInstance',
              seriesMasterId: null,
              onlineMeeting: null,
            },
          ],
        }),
      }),
    );
    const result = await toolJson(app, ToolName.ListEvents, {
      start: '2025-03-04',
      end: '2025-03-05T00:00:00+01:00',
      time_zone: 'Europe/Warsaw',
    });
    expect(result).toEqual({
      time_zone: 'Europe/Warsaw',
      total: 2,
      count: 2,
      events: [
        {
          id: 'ev-1',
          subject: 'Standup',
          start: '2025-03-04T09:00:00',
          end: '2025-03-04T09:15:00',
          location: 'Room 1',
          organizer: 'Bob <bob@example.com>',
          my_response: 'accepted',
          show_as: 'busy',
          online_meeting: 'https://teams.example/join',
          recurring: true,
          series_id: 'series-1',
          preview: 'Daily',
        },
        {
          id: 'ev-2',
          subject: 'Standup',
          start: '2025-03-04T09:00:00',
          end: '2025-03-04T09:15:00',
          location: 'Room 1',
          organizer: 'me',
          show_as: 'busy',
          preview: 'Daily',
        },
      ],
    });
    const call = microsoft.graphCalls()[0];
    expect(query(call)).toMatchObject({
      startDateTime: '2025-03-04T00:00:00Z',
      endDateTime: '2025-03-04T23:00:00Z',
      $orderby: 'start/dateTime',
      $top: '50',
    });
    expect(call?.headers.get('Prefer')).toBe('outlook.timezone="Europe/Warsaw"');
  });

  it('marks all-day and cancelled events', async () => {
    const { app } = setup(
      graph({ 'GET /me/calendarView': () => ({ value: [{ id: 'x', isAllDay: true, isCancelled: true }] }) }),
    );
    const result = await toolJson<{ events: unknown[] }>(app, ToolName.ListEvents, {
      start: '2025-03-04',
      end: '2025-03-05',
    });
    expect(result.events).toEqual([{ id: 'x', subject: '(no title)', all_day: true, cancelled: true }]);
  });

  it('reads another calendar and pages with a cursor of the same kind', async () => {
    const next = 'https://graph.microsoft.com/v1.0/me/calendars/c2/calendarView?startDateTime=a&%24skip=50';
    const { app, microsoft } = setup(
      graph({ 'GET /me/calendars/c2/calendarView': () => ({ value: [], '@odata.nextLink': next }) }),
    );
    const first = await toolJson<{ next_cursor: string }>(app, ToolName.ListEvents, {
      start: '2025-03-01',
      end: '2025-04-01',
      calendar_id: 'c2',
    });
    expect(first.next_cursor).toBe('/me/calendars/c2/calendarView?startDateTime=a&%24skip=50');
    await toolJson(app, ToolName.ListEvents, {
      start: '2025-03-01',
      end: '2025-04-01',
      calendar_id: 'c2',
      cursor: first.next_cursor,
    });
    expect(query(microsoft.graphCalls()[1])).toEqual({ startDateTime: 'a', $skip: '50' });
    expect(
      await toolError(app, ToolName.ListEvents, {
        start: '2025-03-01',
        end: '2025-04-01',
        cursor: '/me/messages',
      }),
    ).toMatch(/does not belong/);
  });

  it('refuses a range that ends before it starts, or a malformed time', async () => {
    const { app, microsoft } = setup();
    expect(await toolError(app, ToolName.ListEvents, { start: '2025-03-05', end: '2025-03-04' })).toMatch(
      /after/,
    );
    const { body } = await callTool(app, ToolName.ListEvents, { start: 'tomorrow', end: '2025-03-04' });
    expect(body.result?.isError).toBe(true);
    const zone = await callTool(app, ToolName.ListEvents, {
      start: '2025-03-04',
      end: '2025-03-05',
      time_zone: 'x"; drop',
    });
    expect(zone.body.result?.isError).toBe(true);
    expect(microsoft.calls).toHaveLength(0);
  });
});

describe('get_event', () => {
  it('reads attendees, recurrence and the description', async () => {
    const { app, microsoft } = setup(
      graph({
        'GET /me/events/ev-1': () => ({
          ...EVENT,
          attendees: [
            {
              emailAddress: { name: 'Ann', address: 'ann@example.com' },
              type: 'required',
              status: { response: 'none' },
            },
          ],
          sensitivity: 'private',
          recurrence: { pattern: { type: 'daily' } },
          webLink: 'https://outlook/ev-1',
          body: { content: 'Agenda:\r\n\r\n\r\n- items' },
        }),
      }),
    );
    expect(await toolJson(app, ToolName.GetEvent, { event_id: 'ev-1' })).toMatchObject({
      time_zone: 'UTC',
      id: 'ev-1',
      attendees: [{ who: 'Ann <ann@example.com>', type: 'required', response: 'none' }],
      sensitivity: 'private',
      recurrence: { pattern: { type: 'daily' } },
      description: 'Agenda:\n\n- items',
      web_link: 'https://outlook/ev-1',
    });
    expect(microsoft.graphCalls()[0]?.headers.get('Prefer')).toBe(
      'outlook.timezone="UTC", outlook.body-content-type="text"',
    );
  });

  it('leaves out what an event does not have', async () => {
    const { app } = setup(graph({ 'GET /me/events/e': () => ({ id: 'e', sensitivity: 'normal' }) }));
    expect(await toolJson(app, ToolName.GetEvent, { event_id: 'e' })).toEqual({
      time_zone: 'UTC',
      id: 'e',
      subject: '(no title)',
      description_chars: 0,
    });
  });
});

describe('create_event', () => {
  it('creates a meeting with attendees, local times kept in their zone', async () => {
    const { app, microsoft } = setup(
      graph({
        'POST /me/events': (call) => ({
          id: 'new',
          webLink: 'https://outlook/new',
          ...(call.body as object),
        }),
      }),
    );
    const result = await toolJson(app, ToolName.CreateEvent, {
      subject: 'Review',
      start: '2025-03-04T10:00',
      end: '2025-03-04T11:00:00Z',
      time_zone: 'Europe/Warsaw',
      location: 'Room 2',
      body: 'Agenda',
      attendees: ['Bob <bob@example.com>'],
      optional_attendees: ['carol@example.com'],
      online_meeting: true,
      show_as: 'tentative',
      reminder_minutes: 10,
      categories: ['Work'],
    });
    expect(microsoft.graphCalls()[0]?.body).toEqual({
      subject: 'Review',
      start: { dateTime: '2025-03-04T10:00', timeZone: 'Europe/Warsaw' },
      end: { dateTime: '2025-03-04T11:00:00', timeZone: 'UTC' },
      isAllDay: false,
      location: { displayName: 'Room 2' },
      body: { contentType: 'Text', content: 'Agenda' },
      attendees: [
        { emailAddress: { address: 'bob@example.com', name: 'Bob' }, type: 'required' },
        { emailAddress: { address: 'carol@example.com' }, type: 'optional' },
      ],
      isOnlineMeeting: true,
      showAs: 'tentative',
      isReminderOn: true,
      reminderMinutesBeforeStart: 10,
      categories: ['Work'],
    });
    expect(microsoft.graphCalls()[0]?.headers.get('Prefer')).toBe('outlook.timezone="Europe/Warsaw"');
    expect(result).toMatchObject({ id: 'new', subject: 'Review', web_link: 'https://outlook/new' });
  });

  it('creates an all-day event in another calendar, and insists on dates for it', async () => {
    const { app, microsoft } = setup(graph({ 'POST /me/calendars/c2/events': () => ({ id: 'd' }) }));
    await toolJson(app, ToolName.CreateEvent, {
      subject: 'Holiday',
      start: '2025-05-01',
      end: '2025-05-02',
      all_day: true,
      calendar_id: 'c2',
    });
    expect(microsoft.graphCalls()[0]?.body).toMatchObject({
      start: { dateTime: '2025-05-01T00:00:00', timeZone: 'UTC' },
      isAllDay: true,
    });
    expect(
      await toolError(app, ToolName.CreateEvent, {
        subject: 'x',
        start: '2025-05-01T10:00',
        end: '2025-05-02',
        all_day: true,
      }),
    ).toMatch(/dates/);
  });
});

describe('update_event', () => {
  it('changes only what is given', async () => {
    const { app, microsoft } = setup(graph({ 'PATCH /me/events/ev-1': () => EVENT }));
    await toolJson(app, ToolName.UpdateEvent, { event_id: 'ev-1', start: '2025-03-04 12:00', attendees: [] });
    expect(microsoft.graphCalls()[0]?.body).toEqual({
      start: { dateTime: '2025-03-04T12:00', timeZone: 'UTC' },
      attendees: [],
    });
    expect(await toolError(app, ToolName.UpdateEvent, { event_id: 'ev-1' })).toMatch(/Nothing to change/);
  });
});

describe('delete_event', () => {
  it('cancels a meeting the user organizes, telling attendees', async () => {
    const { app, microsoft } = setup(
      graph({
        'GET /me/events/ev-1': () => ({
          id: 'ev-1',
          isOrganizer: true,
          attendees: [{ emailAddress: { address: 'b@example.com' } }],
        }),
        'POST /me/events/ev-1/cancel': () => undefined,
      }),
    );
    expect(await toolJson(app, ToolName.DeleteEvent, { event_id: 'ev-1', comment: 'Sorry' })).toMatchObject({
      deleted: true,
    });
    expect(microsoft.graphCalls()[1]?.body).toEqual({ comment: 'Sorry' });
  });

  it('just deletes an event without attendees, or when asked not to cancel', async () => {
    const { app, microsoft } = setup(
      graph({
        'GET /me/events/ev-1': () => ({
          id: 'ev-1',
          isOrganizer: true,
          attendees: [{ emailAddress: { address: 'b@example.com' } }],
        }),
        'GET /me/events/ev-2': () => ({ id: 'ev-2', isOrganizer: true }),
        'DELETE /me/events/ev-1': () => undefined,
        'DELETE /me/events/ev-2': () => undefined,
      }),
    );
    expect(await toolJson(app, ToolName.DeleteEvent, { event_id: 'ev-2' })).toEqual({ deleted: true });
    expect(await toolJson(app, ToolName.DeleteEvent, { event_id: 'ev-1', cancel: false })).toEqual({
      deleted: true,
    });
    expect(microsoft.graphCalls().filter((c) => c.method === 'DELETE')).toHaveLength(2);
  });
});

describe('respond_to_event', () => {
  it.each([
    ['accept', 'accept'],
    ['tentative', 'tentativelyAccept'],
    ['decline', 'decline'],
  ])('%s', async (response, action) => {
    const { app, microsoft } = setup(graph({ [`POST /me/events/ev-1/${action}`]: () => undefined }));
    expect(
      await toolJson(app, ToolName.RespondToEvent, { event_id: 'ev-1', response, comment: 'ok' }),
    ).toEqual({
      response,
      organizer_notified: true,
    });
    expect(microsoft.graphCalls()[0]?.body).toEqual({ comment: 'ok', sendResponse: true });
  });
});

describe('get_schedule', () => {
  it('asks for free/busy of the given people', async () => {
    const { app, microsoft } = setup(
      graph({
        'POST /me/calendar/getSchedule': () => ({
          value: [
            {
              scheduleId: 'bob@example.com',
              availabilityView: '0220',
              scheduleItems: [
                {
                  status: 'busy',
                  start: { dateTime: '2025-03-04T09:30:00.0000000', timeZone: 'UTC' },
                  end: { dateTime: '2025-03-04T10:30:00.0000000', timeZone: 'UTC' },
                },
              ],
            },
            { scheduleId: 'x@other.com', error: { message: 'Not found' } },
          ],
        }),
      }),
    );
    expect(
      await toolJson(app, ToolName.GetSchedule, {
        people: ['Bob <bob@example.com>', 'x@other.com'],
        start: '2025-03-04T09:00',
        end: '2025-03-04T11:00',
      }),
    ).toEqual({
      time_zone: 'UTC',
      total: 2,
      count: 2,
      schedules: [
        {
          person: 'bob@example.com',
          availability: '0220',
          busy: [{ status: 'busy', start: '2025-03-04T09:30:00', end: '2025-03-04T10:30:00' }],
        },
        { person: 'x@other.com', error: 'Not found' },
      ],
    });
    expect(microsoft.graphCalls()[0]?.body).toEqual({
      schedules: ['bob@example.com', 'x@other.com'],
      startTime: { dateTime: '2025-03-04T09:00', timeZone: 'UTC' },
      endTime: { dateTime: '2025-03-04T11:00', timeZone: 'UTC' },
      availabilityViewInterval: 30,
    });
  });
});
