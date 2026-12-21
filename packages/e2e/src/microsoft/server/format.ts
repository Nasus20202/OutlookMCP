/** Response formatting helpers for the mock Microsoft Graph server. */
import { addr, textOf, nextIdValue } from './state.ts';
import type { CalendarEvent, Mailbox, Message, MockUser } from './types.ts';

export function formatMessage(m: Message) {
  return {
    id: m.id,
    subject: m.subject,
    from: addr(m.from),
    sender: addr(m.from),
    toRecipients: m.to.map((t) => addr(t)),
    ccRecipients: m.cc.map((t) => addr(t)),
    receivedDateTime: m.received,
    isRead: m.isRead,
    isDraft: m.isDraft,
    hasAttachments: m.attachments.length > 0,
    importance: m.importance,
    categories: m.categories,
    parentFolderId: m.folder,
    bodyPreview: textOf(m.body).slice(0, 255),
    webLink: `https://outlook.office.com/mail/${m.folder}/id/${m.id}`,
  };
}

export function formatEvent(e: CalendarEvent, user: MockUser) {
  return {
    id: e.id,
    subject: e.subject,
    start: { dateTime: `${e.start}.0000000`, timeZone: 'UTC' },
    end: { dateTime: `${e.end}.0000000`, timeZone: 'UTC' },
    location: { displayName: e.location },
    organizer: addr(e.organizer),
    isOrganizer: e.organizer === user.email,
    responseStatus: { response: e.response },
    attendees: e.attendees.map((a) => ({ ...addr(a), type: 'required', status: { response: 'none' } })),
    body: { contentType: 'text', content: '' },
  };
}

export function createDraft(mailbox: Mailbox, fields: Partial<Message>): Message {
  const d: Message = {
    id: `AAMk-draft-${nextIdValue()}`,
    folder: 'drafts',
    subject: '',
    from: '',
    to: [],
    cc: [],
    body: '',
    bodyType: 'Text',
    received: '2025-03-05T00:00:00Z',
    isRead: true,
    isDraft: true,
    importance: 'normal',
    categories: [],
    attachments: [],
    ...fields,
  };
  mailbox.messages.push(d);
  return d;
}
