import { describe, expect, it } from 'vitest';

import { setup, toolJson } from '../app-test-utils.ts';
import { graphError, type RecordedCall } from '../test-utils.ts';
import { ToolName } from './names.ts';

describe('get_profile', () => {
  it('combines the user and mailbox settings', async () => {
    const { app } = setup((call: RecordedCall) =>
      call.url.pathname.endsWith('/mailboxSettings')
        ? {
            timeZone: 'Central European Standard Time',
            language: { locale: 'pl-PL' },
            workingHours: {
              daysOfWeek: ['monday'],
              startTime: '08:00:00.0000000',
              endTime: '16:00:00.0000000',
              timeZone: { name: 'Central European Standard Time' },
            },
            automaticRepliesSetting: { status: 'disabled' },
          }
        : { displayName: 'Ann', mail: 'ann@example.com', jobTitle: 'Engineer', officeLocation: null },
    );
    expect(await toolJson(app, ToolName.GetProfile)).toEqual({
      name: 'Ann',
      email: 'ann@example.com',
      job_title: 'Engineer',
      time_zone: 'Central European Standard Time',
      language: 'pl-PL',
      working_hours: {
        days: ['monday'],
        start: '08:00:00',
        end: '16:00:00',
        time_zone: 'Central European Standard Time',
      },
      automatic_replies: 'disabled',
    });
  });

  it('still answers when mailbox settings are refused', async () => {
    const { app } = setup((call: RecordedCall) =>
      call.url.pathname.endsWith('/mailboxSettings')
        ? graphError(403, 'ErrorAccessDenied', 'no')
        : { userPrincipalName: 'ann@live.com', preferredLanguage: 'en-US' },
    );
    expect(await toolJson(app, ToolName.GetProfile)).toEqual({ email: 'ann@live.com', language: 'en-US' });
  });
});

describe('list_contacts', () => {
  const CONTACT = {
    id: 'c1',
    displayName: 'Bob Builder',
    emailAddresses: [{ address: 'bob@example.com' }, { name: 'x' }],
    companyName: 'ACME',
    jobTitle: null,
    mobilePhone: '+1 555',
    businessPhones: ['+1 666'],
  };

  it('lists contacts by name', async () => {
    const { app, microsoft } = setup(() => ({ value: [CONTACT, { id: 'c2' }] }));
    expect(await toolJson(app, ToolName.ListContacts)).toEqual({
      total: 2,
      count: 2,
      contacts: [
        {
          id: 'c1',
          name: 'Bob Builder',
          emails: ['bob@example.com'],
          company: 'ACME',
          phones: ['+1 555', '+1 666'],
        },
        { id: 'c2' },
      ],
    });
    expect(Object.fromEntries(microsoft.graphCalls()[0]?.url.searchParams ?? [])).toMatchObject({
      $orderby: 'displayName',
      $top: '50',
    });
  });

  it('searches without ordering', async () => {
    const { app, microsoft } = setup(() => ({ value: [] }));
    await toolJson(app, ToolName.ListContacts, { search: 'Bob "B"' });
    const params = Object.fromEntries(microsoft.graphCalls()[0]?.url.searchParams ?? []);
    expect(params.$search).toBe('"Bob B"');
    expect(params.$orderby).toBeUndefined();
  });
});
