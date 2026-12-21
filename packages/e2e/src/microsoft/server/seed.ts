/** Seed data for the mock Microsoft Graph server. */
import type { Mailbox, MockUser } from './types.ts';

export function seed(user: MockUser): Mailbox {
  return {
    messages: [
      {
        id: 'AAMk-msg-report',
        folder: 'inbox',
        subject: 'Quarterly report',
        from: 'bob@contoso.com',
        to: [user.email],
        cc: [],
        body: 'Hi,\n\nthe numbers for Q1 are attached.\n\nBob',
        bodyType: 'Text',
        received: '2025-03-04T09:00:00Z',
        isRead: false,
        isDraft: false,
        importance: 'high',
        categories: [],
        attachments: [
          { id: 'att-csv', name: 'q1.csv', contentType: 'text/csv', content: 'month,revenue\njan,10\n' },
        ],
      },
      {
        id: 'AAMk-msg-lunch',
        folder: 'inbox',
        subject: 'Lunch on Friday?',
        from: 'carol@fabrikam.com',
        to: [user.email],
        cc: ['bob@contoso.com'],
        body: '<p>Shall we have <b>lunch</b> on Friday?</p>',
        bodyType: 'HTML',
        received: '2025-03-03T12:00:00Z',
        isRead: true,
        isDraft: false,
        importance: 'normal',
        categories: [],
        attachments: [],
      },
    ],
    events: [
      {
        id: 'AAMk-ev-standup',
        subject: 'Standup',
        start: '2025-03-04T09:00:00',
        end: '2025-03-04T09:15:00',
        location: 'Room 1',
        attendees: [user.email],
        organizer: 'bob@contoso.com',
        response: 'notResponded',
      },
    ],
    sent: [],
  };
}
