import * as z from 'zod/v4';

import { defineTool, Effect } from './define.ts';
import { ToolName } from './names.ts';
import { cursor, fetchPage, limit, nextCursor } from './paging.ts';
import { compact } from './shape.ts';

interface GraphUser {
  displayName?: string | null;
  mail?: string | null;
  userPrincipalName?: string | null;
  jobTitle?: string | null;
  officeLocation?: string | null;
  preferredLanguage?: string | null;
}

interface GraphMailboxSettings {
  timeZone?: string;
  language?: { locale?: string };
  workingHours?: {
    daysOfWeek?: string[];
    startTime?: string;
    endTime?: string;
    timeZone?: { name?: string };
  };
  automaticRepliesSetting?: { status?: string };
}

interface GraphContact {
  id: string;
  displayName?: string;
  emailAddresses?: { name?: string; address?: string }[];
  companyName?: string | null;
  jobTitle?: string | null;
  mobilePhone?: string | null;
  businessPhones?: string[];
}

const CONTACT_LISTS = /^\/me\/contacts$/;

export const PROFILE_TOOLS = [
  defineTool({
    name: ToolName.GetProfile,
    effect: Effect.Read,
    description:
      'Who is signed in: name, email address, and mailbox settings (time zone, language, working hours, ' +
      'whether automatic replies are on). Call it first when a task needs the user’s address or time zone.',
    input: z.object({}),
    async run({ graph }) {
      const [user, settings] = await Promise.all([
        graph.get<GraphUser>('/me', {
          $select: 'displayName,mail,userPrincipalName,jobTitle,officeLocation,preferredLanguage',
        }),
        // Personal accounts and some tenants refuse mailbox settings; the profile is still worth having.
        graph.get<GraphMailboxSettings>('/me/mailboxSettings').catch(() => undefined),
      ]);
      const hours = settings?.workingHours;
      return compact({
        name: user.displayName ?? undefined,
        email: user.mail ?? user.userPrincipalName ?? undefined,
        job_title: user.jobTitle ?? undefined,
        office: user.officeLocation ?? undefined,
        time_zone: settings?.timeZone,
        language: settings?.language?.locale ?? user.preferredLanguage ?? undefined,
        working_hours: hours?.startTime
          ? compact({
              days: hours.daysOfWeek,
              start: hours.startTime.replace(/\.0+$/, ''),
              end: hours.endTime?.replace(/\.0+$/, ''),
              time_zone: hours.timeZone?.name,
            })
          : undefined,
        automatic_replies: settings?.automaticRepliesSetting?.status,
      });
    },
  }),
  defineTool({
    name: ToolName.ListContacts,
    effect: Effect.Read,
    description:
      'List or search the user’s Outlook contacts: name, email addresses, company and phone numbers. Use ' +
      '`search` to find someone’s address by name before writing to them.',
    input: z.object({
      search: z.string().min(1).max(200).optional().describe('words of the name or address to look for'),
      limit: limit(50, 250),
      cursor,
    }),
    async run({ graph }, input) {
      const query: Record<string, string | number> = {
        $top: input.limit,
        $select: 'id,displayName,emailAddresses,companyName,jobTitle,mobilePhone,businessPhones',
      };
      if (input.search === undefined) query.$orderby = 'displayName';
      else query.$search = `"${input.search.replaceAll('"', '')}"`;
      const result = await fetchPage<GraphContact>(graph, CONTACT_LISTS, '/me/contacts', query, input.cursor);
      const contacts = result.value.map((c) =>
        compact({
          id: c.id,
          name: c.displayName,
          emails: c.emailAddresses?.map((e) => e.address).filter((a): a is string => Boolean(a)),
          company: c.companyName ?? undefined,
          job_title: c.jobTitle ?? undefined,
          phones: [c.mobilePhone, ...(c.businessPhones ?? [])].filter((p): p is string => Boolean(p)),
        }),
      );
      return compact({
        total: contacts.length,
        count: contacts.length,
        contacts,
        next_cursor: nextCursor(result),
      });
    },
  }),
];
