import * as z from 'zod/v4';

import { seg } from '../microsoft/graph.ts';
import { defineTool, Effect, ToolError } from './define.ts';
import { ToolName } from './names.ts';
import { cursor, fetchPage, type GraphPage, limit, nextCursor } from './paging.ts';
import {
  bodyType,
  compact,
  graphBody,
  type GraphRecipient,
  itemId,
  keptLists,
  page,
  person,
  recipient,
  recipientList,
  tidyText,
  toRecipients,
} from './shape.ts';

interface GraphDateTime {
  dateTime: string;
  timeZone: string;
}

interface GraphAttendee extends GraphRecipient {
  type?: string;
  status?: { response?: string };
}

interface GraphEvent {
  id: string;
  subject?: string | null;
  start?: GraphDateTime;
  end?: GraphDateTime;
  isAllDay?: boolean;
  location?: { displayName?: string | null };
  organizer?: GraphRecipient;
  attendees?: GraphAttendee[];
  isOrganizer?: boolean;
  responseStatus?: { response?: string };
  showAs?: string;
  isCancelled?: boolean;
  isOnlineMeeting?: boolean;
  onlineMeeting?: { joinUrl?: string | null } | null;
  type?: string;
  seriesMasterId?: string | null;
  categories?: string[];
  bodyPreview?: string;
  body?: { content?: string };
  webLink?: string;
  recurrence?: unknown;
  sensitivity?: string;
}

interface GraphCalendar {
  id: string;
  name?: string;
  color?: string;
  isDefaultCalendar?: boolean;
  canEdit?: boolean;
  owner?: { name?: string; address?: string };
}

const EVENT_FIELDS =
  'id,subject,start,end,isAllDay,location,organizer,isOrganizer,responseStatus,showAs,isCancelled,' +
  'isOnlineMeeting,onlineMeeting,type,seriesMasterId,categories,bodyPreview';

/** The `outlook.timezone` preference, so Graph answers in the zone the model asked for. */
const zonePrefer = (zone: string) => [`outlook.timezone="${zone.replaceAll('"', '')}"`];

const timeZone = z
  .string()
  .min(1)
  .max(100)
  .regex(/^[\w/+\- ]+$/, 'Expected an IANA or Windows time zone name')
  .default('UTC')
  .describe(
    'time zone for the times returned and for times given without an offset, e.g. Europe/Warsaw (default UTC; get_profile has the user’s)',
  );

/** ISO date or date-time. A plain date is the start of that day. */
const isoTime = (description: string) =>
  z
    .string()
    .regex(
      /^\d{4}-\d{2}-\d{2}(?:[T ][\d:.]+(?:Z|[+-]\d{2}:?\d{2})?)?$/,
      'Expected an ISO 8601 date or date-time',
    )
    .describe(description);

/** Graph's `{ dateTime, timeZone }` for a local time in `zone`; an explicit offset is turned into UTC. */
function graphTime(value: string, zone: string): GraphDateTime {
  const withTime = value.length === 10 ? `${value}T00:00:00` : value.replace(' ', 'T');
  if (/(?:Z|[+-]\d{2}:?\d{2})$/.test(withTime)) {
    return { dateTime: new Date(withTime).toISOString().replace(/\.\d{3}Z$/, ''), timeZone: 'UTC' };
  }
  return { dateTime: withTime, timeZone: zone };
}

/** For calendarView, which wants an instant: a local time is read as UTC unless it carries an offset. */
const rangeTime = (value: string) => `${graphTime(value, 'UTC').dateTime}Z`;

/** `2025-03-04T09:00:00.0000000` → `2025-03-04T09:00:00`: the zone is said once, in `time_zone`. */
const time = (t: GraphDateTime | undefined) => t?.dateTime.replace(/\.0+$/, '');

function summarizeEvent(e: GraphEvent) {
  return compact({
    id: e.id,
    subject: e.subject ?? '(no title)',
    start: time(e.start),
    end: time(e.end),
    all_day: e.isAllDay ? true : undefined,
    location: e.location?.displayName ?? undefined,
    organizer: e.isOrganizer ? 'me' : person(e.organizer),
    my_response: e.isOrganizer ? undefined : e.responseStatus?.response,
    show_as: e.showAs,
    cancelled: e.isCancelled ? true : undefined,
    online_meeting: e.onlineMeeting?.joinUrl ?? undefined,
    recurring: e.type === 'occurrence' || e.type === 'exception' ? true : undefined,
    series_id: e.seriesMasterId ?? undefined,
    categories: e.categories,
    preview: e.bodyPreview?.trim(),
  });
}

const calendarPath = (calendarId: string | undefined) =>
  calendarId === undefined ? '/me' : `/me/calendars/${seg(calendarId)}`;

const EVENT_LISTS = /^\/me\/(?:calendars\/[^/]+\/)?calendarView$/;

const attendeeList = z
  .array(recipient)
  .max(500)
  .describe('attendees: "address" or "Name <address>"; they get an invitation');

const optionalAttendees = z.array(recipient).max(500).describe('optional attendees');

/** Attendees for Graph; undefined when neither list was given, so an update leaves them alone. */
function toAttendees(required: string[] | undefined, optional: string[] | undefined) {
  if (required === undefined && optional === undefined) return undefined;
  const typed = (list: string[] | undefined, type: string) =>
    (toRecipients(list) ?? []).map((r) => ({ ...r, type }));
  return [...typed(required, 'required'), ...typed(optional, 'optional')];
}

const eventFields = {
  subject: z.string().min(1).max(255).describe('title'),
  start: isoTime(
    'start, e.g. 2025-03-04T09:00 (in `time_zone`) or with an offset; a date for all-day events',
  ),
  end: isoTime('end, after the start; for all-day events the day after the last day'),
  time_zone: timeZone,
  all_day: z.boolean().default(false).describe('an all-day event: give dates for start and end'),
  location: z.string().max(500).optional().describe('where'),
  body: z.string().max(100_000).optional().describe('description'),
  body_type: bodyType,
  attendees: attendeeList.optional(),
  optional_attendees: optionalAttendees.optional(),
  online_meeting: z
    .boolean()
    .optional()
    .describe('add a Teams (or Skype) meeting link, when the account supports it'),
  show_as: z
    .enum(['free', 'tentative', 'busy', 'oof', 'workingElsewhere'])
    .optional()
    .describe('how it shows on the schedule'),
  reminder_minutes: z
    .number()
    .int()
    .min(0)
    .max(40_320)
    .optional()
    .describe('reminder this many minutes before'),
  categories: z.array(z.string().min(1).max(255)).max(50).optional().describe('categories'),
};

interface EventInput {
  subject?: string | undefined;
  start?: string | undefined;
  end?: string | undefined;
  time_zone: string;
  all_day?: boolean | undefined;
  location?: string | undefined;
  body?: string | undefined;
  body_type: 'text' | 'html';
  attendees?: string[] | undefined;
  optional_attendees?: string[] | undefined;
  online_meeting?: boolean | undefined;
  show_as?: string | undefined;
  reminder_minutes?: number | undefined;
  categories?: string[] | undefined;
}

function eventBody(input: EventInput) {
  if (input.all_day && [input.start, input.end].some((t) => t !== undefined && t.length !== 10))
    throw new ToolError('An all-day event takes dates (YYYY-MM-DD) for start and end.');
  return {
    ...compact({
      subject: input.subject,
      start: input.start === undefined ? undefined : graphTime(input.start, input.time_zone),
      end: input.end === undefined ? undefined : graphTime(input.end, input.time_zone),
      isAllDay: input.all_day,
      location: input.location === undefined ? undefined : { displayName: input.location },
      body: input.body === undefined ? undefined : graphBody(input.body, input.body_type),
      isOnlineMeeting: input.online_meeting,
      showAs: input.show_as,
      isReminderOn: input.reminder_minutes === undefined ? undefined : true,
      reminderMinutesBeforeStart: input.reminder_minutes,
    }),
    // A list given replaces the old one, so an empty one clears it.
    ...keptLists({
      attendees: toAttendees(input.attendees, input.optional_attendees),
      categories: input.categories,
    }),
  };
}

const EVENT_FROM = 'list_events';

function eventDetails(e: GraphEvent, offset: number, maxChars: number) {
  const description = page(tidyText(e.body?.content ?? ''), offset, maxChars);
  return compact({
    ...summarizeEvent(e),
    preview: undefined,
    attendees: e.attendees?.map((a) =>
      compact({ who: person(a), type: a.type, response: a.status?.response }),
    ),
    sensitivity: e.sensitivity !== 'normal' ? e.sensitivity : undefined,
    recurrence: e.recurrence ?? undefined,
    web_link: e.webLink,
    description: description.text,
    description_chars: description.total_chars,
    next_offset: description.next_offset,
  });
}

export const CALENDAR_TOOLS = [
  defineTool({
    name: ToolName.ListCalendars,
    effect: Effect.Read,
    description:
      'List the user’s calendars (their own and shared ones) with an `id` for list_events and create_event, ' +
      'which use the default calendar when none is given.',
    input: z.object({}),
    async run({ graph }) {
      const result = await graph.get<GraphPage<GraphCalendar>>('/me/calendars', {
        $top: 100,
        $select: 'id,name,color,isDefaultCalendar,canEdit,owner',
      });
      const calendars = result.value.map((c) =>
        compact({
          id: c.id,
          name: c.name,
          default: c.isDefaultCalendar ? true : undefined,
          read_only: c.canEdit === false ? true : undefined,
          owner: c.owner?.address,
        }),
      );
      return { total: calendars.length, count: calendars.length, calendars };
    },
  }),
  defineTool({
    name: ToolName.ListEvents,
    effect: Effect.Read,
    description:
      'List calendar events between two times, in order, with recurring meetings expanded into their ' +
      'occurrences: title, start and end in `time_zone`, location, organizer, your response, online meeting ' +
      'link. For "what is on today/this week". Pass an `id` to get_event for attendees and the description.',
    input: z.object({
      start: isoTime('start of the range (a date or date-time; without an offset it is UTC)'),
      end: isoTime('end of the range'),
      time_zone: timeZone,
      calendar_id: itemId('list_calendars')
        .optional()
        .describe('`id` from list_calendars; default calendar if left out'),
      limit: limit(50, 250),
      cursor,
    }),
    async run({ graph }, input) {
      const startDateTime = rangeTime(input.start);
      const endDateTime = rangeTime(input.end);
      if (Date.parse(endDateTime) <= Date.parse(startDateTime))
        throw new ToolError('`end` must be after `start`.');
      const result = await fetchPage<GraphEvent>(
        graph,
        EVENT_LISTS,
        `${calendarPath(input.calendar_id)}/calendarView`,
        { startDateTime, endDateTime, $select: EVENT_FIELDS, $orderby: 'start/dateTime', $top: input.limit },
        input.cursor,
        zonePrefer(input.time_zone),
      );
      const events = result.value.map(summarizeEvent);
      return compact({
        time_zone: input.time_zone,
        total: events.length,
        count: events.length,
        events,
        next_cursor: nextCursor(result),
      });
    },
  }),
  defineTool({
    name: ToolName.GetEvent,
    effect: Effect.Read,
    description:
      'Read one event in full: times, location, organizer, every attendee with their response, how it repeats, ' +
      'and its description as text (paged with `offset` when long).',
    input: z.object({
      event_id: itemId(EVENT_FROM),
      time_zone: timeZone,
      offset: z.number().int().min(0).default(0).describe('character of the description to start from'),
      max_chars: z
        .number()
        .int()
        .min(500)
        .max(60_000)
        .default(20_000)
        .describe('most characters of the description'),
    }),
    async run({ graph }, input) {
      const e = await graph.get<GraphEvent>(
        `/me/events/${seg(input.event_id)}`,
        { $select: `${EVENT_FIELDS},attendees,body,webLink,recurrence,sensitivity` },
        [...zonePrefer(input.time_zone), 'outlook.body-content-type="text"'],
      );
      return { time_zone: input.time_zone, ...eventDetails(e, input.offset, input.max_chars) };
    },
  }),
  defineTool({
    name: ToolName.CreateEvent,
    effect: Effect.Write,
    description:
      'Create a calendar event. With `attendees` it is a meeting and Outlook sends them invitations right away, ' +
      'so confirm the details with the user before inviting anyone. Returns the event `id`.',
    input: z.object({
      ...eventFields,
      calendar_id: itemId('list_calendars')
        .optional()
        .describe('`id` from list_calendars; default calendar if left out'),
    }),
    async run({ graph }, { calendar_id, ...input }) {
      const e = await graph.request<GraphEvent>(`${calendarPath(calendar_id)}/events`, {
        method: 'POST',
        body: eventBody(input),
        prefer: zonePrefer(input.time_zone),
      });
      return { time_zone: input.time_zone, ...summarizeEvent(e), web_link: e.webLink };
    },
  }),
  defineTool({
    name: ToolName.UpdateEvent,
    effect: Effect.Write,
    description:
      'Change an event the user organizes: time, title, place, description, attendees. Only the fields given ' +
      'change; a list given replaces the old one. Attendees are told about the change.',
    input: z
      .object(eventFields)
      .omit({ time_zone: true, body_type: true })
      .partial()
      .extend({
        event_id: itemId(EVENT_FROM),
        time_zone: eventFields.time_zone,
        body_type: bodyType,
        all_day: z
          .boolean()
          .optional()
          .describe('make it an all-day event (dates for start and end), or not'),
      }),
    async run({ graph }, { event_id, ...input }) {
      const changes = eventBody(input);
      if (Object.keys(changes).length === 0)
        throw new ToolError('Nothing to change: give at least one field.');
      const e = await graph.request<GraphEvent>(`/me/events/${seg(event_id)}`, {
        method: 'PATCH',
        body: changes,
        prefer: zonePrefer(input.time_zone),
      });
      return { time_zone: input.time_zone, ...summarizeEvent(e) };
    },
  }),
  defineTool({
    name: ToolName.DeleteEvent,
    effect: Effect.Destructive,
    description:
      'Delete an event. For a meeting the user organizes, `cancel` sends attendees a cancellation (with ' +
      '`comment`); otherwise it is just removed from the calendar. To turn down someone else’s invitation, ' +
      'use respond_to_event instead.',
    input: z.object({
      event_id: itemId(EVENT_FROM),
      cancel: z
        .boolean()
        .default(true)
        .describe('for a meeting the user organizes: tell attendees it is cancelled'),
      comment: z.string().max(10_000).optional().describe('message sent with the cancellation'),
    }),
    async run({ graph }, input) {
      const path = `/me/events/${seg(input.event_id)}`;
      const e = await graph.get<GraphEvent>(path, { $select: 'id,isOrganizer,attendees' });
      if (input.cancel && e.isOrganizer && (e.attendees?.length ?? 0) > 0) {
        await graph.request(`${path}/cancel`, { method: 'POST', body: { comment: input.comment ?? '' } });
        return { deleted: true, note: 'The meeting was cancelled and attendees were told.' };
      }
      await graph.request(path, { method: 'DELETE' });
      return { deleted: true };
    },
  }),
  defineTool({
    name: ToolName.RespondToEvent,
    effect: Effect.Write,
    description:
      'Accept, tentatively accept or decline a meeting invitation. With `send_response` (default) the organizer ' +
      'is told, with the optional `comment`.',
    input: z.object({
      event_id: itemId(EVENT_FROM),
      response: z.enum(['accept', 'tentative', 'decline']).describe('the answer'),
      comment: z.string().max(10_000).optional().describe('message to the organizer'),
      send_response: z.boolean().default(true).describe('tell the organizer'),
    }),
    async run({ graph }, input) {
      const action = { accept: 'accept', tentative: 'tentativelyAccept', decline: 'decline' }[input.response];
      await graph.request(`/me/events/${seg(input.event_id)}/${action}`, {
        method: 'POST',
        body: compact({ comment: input.comment, sendResponse: input.send_response }),
      });
      return { response: input.response, organizer_notified: input.send_response };
    },
  }),
  defineTool({
    name: ToolName.GetSchedule,
    effect: Effect.Read,
    description:
      'Free/busy times of people (colleagues in the same organisation, or the user) between two times, to find ' +
      'a slot for a meeting. Each person gets their busy blocks and, at `interval` minutes, a string of digits: ' +
      '0 free, 1 tentative, 2 busy, 3 away, 4 working elsewhere. Works for work and school accounts.',
    input: z.object({
      people: z
        .array(recipient)
        .min(1)
        .max(20)
        .describe('email addresses to look up, the user’s own included if wanted'),
      start: isoTime('start of the range'),
      end: isoTime('end of the range'),
      time_zone: timeZone,
      interval: z.number().int().min(5).max(1440).default(30).describe('minutes per digit of `availability`'),
    }),
    async run({ graph }, input) {
      const result = await graph.request<{
        value: {
          scheduleId: string;
          availabilityView?: string;
          error?: { message?: string };
          scheduleItems?: { status?: string; start?: GraphDateTime; end?: GraphDateTime; subject?: string }[];
        }[];
      }>('/me/calendar/getSchedule', {
        method: 'POST',
        body: {
          schedules: recipientList(input.people).map((r) => r.emailAddress.address),
          startTime: graphTime(input.start, input.time_zone),
          endTime: graphTime(input.end, input.time_zone),
          availabilityViewInterval: input.interval,
        },
        prefer: zonePrefer(input.time_zone),
      });
      const schedules = result.value.map((s) =>
        compact({
          person: s.scheduleId,
          availability: s.availabilityView,
          busy: s.scheduleItems?.map((i) =>
            compact({ status: i.status, start: time(i.start), end: time(i.end), subject: i.subject }),
          ),
          error: s.error?.message,
        }),
      );
      return {
        time_zone: input.time_zone,
        total: schedules.length,
        count: schedules.length,
        schedules,
      };
    },
  }),
];
