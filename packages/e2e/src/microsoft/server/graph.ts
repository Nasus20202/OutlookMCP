/** Microsoft Graph API endpoints for the mock server. */
import {
  graphError,
  textOf,
  access,
  mailboxes,
  nextIdValue,
} from './state.ts';
import { seed } from './seed.ts';
import { formatMessage, formatEvent, createDraft } from './format.ts';
import type { GraphRequest, Message } from './types.ts';

interface GraphBody {
  subject?: string;
  body?: { content?: string };
  toRecipients?: { emailAddress: { address: string } }[];
  ccRecipients?: { emailAddress: { address: string } }[];
  comment?: string;
  isRead?: boolean;
  categories?: string[];
  destinationId?: string;
  message?: {
    subject?: string;
    toRecipients?: { emailAddress: { address: string } }[];
  };
  start?: { dateTime?: string };
  end?: { dateTime?: string };
  location?: { displayName?: string };
  attendees?: { emailAddress: { address: string } }[];
}

export async function handleGraph(
  request: GraphRequest,
  url: URL,
  path: string,
  body: unknown,
): Promise<Response> {
  const bearer = /^Bearer (.+)$/.exec(request.headers.get('authorization') ?? '')?.[1] ?? '';
  const user = access.get(bearer);
  if (!user) return graphError(401, 'InvalidAuthenticationToken', 'Access token is empty or invalid.');
  const mailbox = mailboxes.get(user.email) ?? seed(user);
  const input = (body ?? {}) as GraphBody;
  const recipients = (list: { emailAddress: { address: string } }[] | undefined): string[] =>
    (list ?? []).map((r) => r.emailAddress.address);
  const html = request.headers.get('prefer')?.includes('body-content-type="html"');
  const find = (id: string | undefined): Message | undefined =>
    mailbox.messages.find((m) => m.id === id);
  const notFound = (): Response =>
    graphError(404, 'ErrorItemNotFound', 'The specified object was not found in the store.');
  const route = `${request.method} ${path}`;
  let match: RegExpExecArray | null;

  if (route === 'GET /me')
    return Response.json({ displayName: user.name, mail: user.email, userPrincipalName: user.email });
  if (route === 'GET /me/mailboxSettings')
    return Response.json({
      timeZone: 'UTC',
      language: { locale: 'en-US' },
      automaticRepliesSetting: { status: 'disabled' },
    });
  if (route === 'GET /me/mailFolders')
    return Response.json({
      value: ['inbox', 'drafts', 'sentitems'].map((f) => ({
        id: f,
        displayName: f,
        totalItemCount: mailbox.messages.filter((m) => m.folder === f).length,
        unreadItemCount: mailbox.messages.filter((m) => m.folder === f && !m.isRead).length,
        childFolderCount: 0,
      })),
    });
  if ((match = /^GET \/me(?:\/mailFolders\/([^/]+))?\/messages$/.exec(route))) {
    const search = url.searchParams.get('$search');
    if (search !== null && request.headers.get('consistencylevel') !== 'eventual')
      return graphError(400, 'BadRequest', 'Search requires the ConsistencyLevel header.');
    const words = (search ?? '').replace(/"/g, '').toLowerCase().split(/\s+/).filter(Boolean);
    const found = mailbox.messages
      .filter((m) => match?.[1] === undefined || m.folder === match[1])
      .filter((m) => words.every((w) => `${m.subject} ${textOf(m.body)} ${m.from}`.toLowerCase().includes(w)))
      .filter((m) => !url.searchParams.get('$filter')?.includes('isRead eq false') || !m.isRead)
      .sort((a, b) => b.received.localeCompare(a.received));
    return Response.json({ value: found.map((m) => formatMessage(m)) });
  }
  if ((match = /^GET \/me\/messages\/([^/]+)$/.exec(route))) {
    const m = find(match[1]);
    if (!m) return notFound();
    const content = html || m.bodyType === 'Text' ? m.body : textOf(m.body);
    return Response.json({ ...formatMessage(m), body: { contentType: html ? 'html' : 'text', content } });
  }
  if ((match = /^GET \/me\/messages\/([^/]+)\/attachments$/.exec(route))) {
    const m = find(match[1]);
    if (!m) return notFound();
    return Response.json({
      value: m.attachments.map((a) => ({
        '@odata.type': '#microsoft.graph.fileAttachment',
        id: a.id,
        name: a.name,
        contentType: a.contentType,
        size: a.content.length,
        isInline: false,
      })),
    });
  }
  if ((match = /^GET \/me\/messages\/([^/]+)\/attachments\/([^/]+)(\/\$value)?$/.exec(route))) {
    const a = find(match[1])?.attachments.find((x) => x.id === match?.[2]);
    if (!a) return notFound();
    if (match[3]) return new Response(a.content, { headers: { 'Content-Type': a.contentType } });
    return Response.json({
      '@odata.type': '#microsoft.graph.fileAttachment',
      id: a.id,
      name: a.name,
      contentType: a.contentType,
      size: a.content.length,
    });
  }
  if (route === 'POST /me/messages') {
    const d = createDraft(mailbox, {
      subject: typeof input.subject === 'string' ? input.subject : '',
      body: String(input.body?.content ?? ''),
      to: recipients(input.toRecipients),
      cc: recipients(input.ccRecipients),
      from: user.email,
    });
    return Response.json(formatMessage(d), { status: 201 });
  }
  if ((match = /^POST \/me\/messages\/([^/]+)\/(createReply|createReplyAll|createForward)$/.exec(route))) {
    const original = find(match[1]);
    if (!original) return notFound();
    const forward = match[2] === 'createForward';
    const d = createDraft(mailbox, {
      subject: `${forward ? 'FW' : 'RE'}: ${original.subject}`,
      body: `${typeof input.comment === 'string' ? input.comment : ''}\n\n-----\n${textOf(original.body)}`,
      to: forward ? recipients(input.toRecipients) : [original.from],
      cc: match[2] === 'createReplyAll' ? original.cc : [],
      from: user.email,
    });
    return Response.json(formatMessage(d), { status: 201 });
  }
  if ((match = /^PATCH \/me\/messages\/([^/]+)$/.exec(route))) {
    const m = find(match[1]);
    if (!m) return notFound();
    if (typeof input.subject === 'string') m.subject = input.subject;
    if (input.isRead !== undefined) m.isRead = Boolean(input.isRead);
    if (input.toRecipients !== undefined) m.to = recipients(input.toRecipients);
    if (input.body !== undefined) m.body = String(input.body.content);
    if (input.categories !== undefined) m.categories = input.categories;
    return Response.json(formatMessage(m));
  }
  if ((match = /^POST \/me\/messages\/([^/]+)\/send$/.exec(route))) {
    const m = find(match[1]);
    if (!m?.isDraft) return notFound();
    m.isDraft = false;
    m.folder = 'sentitems';
    mailbox.sent.push(m);
    return new Response(null, { status: 202 });
  }
  if (route === 'POST /me/sendMail') {
    const msg = input.message ?? {};
    mailbox.sent.push({
      ...createDraft(mailbox, {
        subject: String(msg.subject),
        to: recipients(msg.toRecipients),
        from: user.email,
      }),
      isDraft: false,
      folder: 'sentitems',
    });
    return new Response(null, { status: 202 });
  }
  if ((match = /^POST \/me\/messages\/([^/]+)\/move$/.exec(route))) {
    const m = find(match[1]);
    if (!m) return notFound();
    m.folder = String(input.destinationId);
    m.id = `${m.id}-moved`;
    return Response.json(formatMessage(m), { status: 201 });
  }
  if (route === 'GET /me/calendarView') {
    const start = url.searchParams.get('startDateTime') ?? '';
    const end = url.searchParams.get('endDateTime') ?? '';
    if (!start || !end)
      return graphError(400, 'ErrorInvalidParameter', 'startDateTime and endDateTime are required.');
    const inRange = mailbox.events.filter((e) => `${e.start}Z` < end && `${e.end}Z` > start);
    return Response.json({ value: inRange.map((e) => formatEvent(e, user)) });
  }
  if ((match = /^GET \/me\/events\/([^/]+)$/.exec(route))) {
    const e = mailbox.events.find((x) => x.id === match?.[1]);
    return e ? Response.json(formatEvent(e, user)) : notFound();
  }
  if ((match = /^PATCH \/me\/events\/([^/]+)$/.exec(route))) {
    const e = mailbox.events.find((x) => x.id === match?.[1]);
    if (!e) return notFound();
    if (typeof input.subject === 'string') e.subject = input.subject;
    if (input.start?.dateTime) e.start = input.start.dateTime.replace(/\.\d+$/, '');
    if (input.end?.dateTime) e.end = input.end.dateTime.replace(/\.\d+$/, '');
    if (input.location?.displayName) e.location = input.location.displayName;
    return Response.json(formatEvent(e, user));
  }
  if (route === 'POST /me/events') {
    const time = (t: { dateTime?: string } | undefined): string => String(t?.dateTime);
    const e = {
      id: `AAMk-ev-${nextIdValue()}`,
      subject: String(input.subject),
      start: time(input.start),
      end: time(input.end),
      location: String(input.location?.displayName ?? ''),
      attendees: recipients(input.attendees),
      organizer: user.email,
      response: 'organizer',
    };
    mailbox.events.push(e);
    return Response.json(formatEvent(e, user), { status: 201 });
  }
  if ((match = /^POST \/me\/events\/([^/]+)\/(accept|tentativelyAccept|decline)$/.exec(route))) {
    const e = mailbox.events.find((x) => x.id === match?.[1]);
    if (!e) return notFound();
    e.response = { accept: 'accepted', tentativelyAccept: 'tentativelyAccepted', decline: 'declined' }[
      match[2] as 'accept' | 'tentativelyAccept' | 'decline'
    ];
    return new Response(null, { status: 202 });
  }
  return graphError(400, 'BadRequest', `The mock does not know ${route}.`);
}
