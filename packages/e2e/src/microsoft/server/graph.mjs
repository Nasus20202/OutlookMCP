// Microsoft Graph API endpoints for the mock server.
import {
  token,
  graphError,
  textOf,
  access,
  mailboxes,
  nextIdValue,
} from './state.mjs';
import { seed } from './seed.mjs';
import { message, event, draft } from './format.mjs';

export async function handleGraph(request, url, path, body) {
  const bearer = /^Bearer (.+)$/.exec(request.headers.get('authorization') ?? '')?.[1] ?? '';
  const user = access.get(bearer);
  if (!user) return graphError(401, 'InvalidAuthenticationToken', 'Access token is empty or invalid.');
  const mailbox = mailboxes.get(user.email) ?? seed(user);
  const input = body ?? {};
  const recipients = (list) => (list ?? []).map((r) => r.emailAddress.address);
  const html = request.headers.get('prefer')?.includes('body-content-type="html"');
  const find = (id) => mailbox.messages.find((m) => m.id === id);
  const notFound = () => graphError(404, 'ErrorItemNotFound', 'The specified object was not found in the store.');
  const route = `${request.method} ${path}`;
  let match;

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
    return Response.json({ value: found.map((m) => message(m)) });
  }
  if ((match = /^GET \/me\/messages\/([^/]+)$/.exec(route))) {
    const m = find(match[1]);
    if (!m) return notFound();
    const content = html || m.bodyType === 'Text' ? m.body : textOf(m.body);
    return Response.json({ ...message(m), body: { contentType: html ? 'html' : 'text', content } });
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
    const d = draft(mailbox, {
      subject: typeof input.subject === 'string' ? input.subject : '',
      body: String(input.body?.content ?? ''),
      to: recipients(input.toRecipients),
      cc: recipients(input.ccRecipients),
      from: user.email,
    });
    return Response.json(message(d), { status: 201 });
  }
  if ((match = /^POST \/me\/messages\/([^/]+)\/(createReply|createReplyAll|createForward)$/.exec(route))) {
    const original = find(match[1]);
    if (!original) return notFound();
    const forward = match[2] === 'createForward';
    const d = draft(mailbox, {
      subject: `${forward ? 'FW' : 'RE'}: ${original.subject}`,
      body: `${typeof input.comment === 'string' ? input.comment : ''}\n\n-----\n${textOf(original.body)}`,
      to: forward ? recipients(input.toRecipients) : [original.from],
      cc: match[2] === 'createReplyAll' ? original.cc : [],
      from: user.email,
    });
    return Response.json(message(d), { status: 201 });
  }
  if ((match = /^PATCH \/me\/messages\/([^/]+)$/.exec(route))) {
    const m = find(match[1]);
    if (!m) return notFound();
    if (typeof input.subject === 'string') m.subject = input.subject;
    if (input.isRead !== undefined) m.isRead = Boolean(input.isRead);
    if (input.toRecipients !== undefined) m.to = recipients(input.toRecipients);
    if (input.body !== undefined) m.body = String(input.body.content);
    if (input.categories !== undefined) m.categories = input.categories;
    return Response.json(message(m));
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
      ...draft(mailbox, {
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
    return Response.json(message(m), { status: 201 });
  }
  if (route === 'GET /me/calendarView') {
    const start = url.searchParams.get('startDateTime') ?? '';
    const end = url.searchParams.get('endDateTime') ?? '';
    if (!start || !end)
      return graphError(400, 'ErrorInvalidParameter', 'startDateTime and endDateTime are required.');
    const inRange = mailbox.events.filter((e) => `${e.start}Z` < end && `${e.end}Z` > start);
    return Response.json({ value: inRange.map((e) => event(e, user)) });
  }
  if ((match = /^GET \/me\/events\/([^/]+)$/.exec(route))) {
    const e = mailbox.events.find((x) => x.id === match?.[1]);
    return e ? Response.json(event(e, user)) : notFound();
  }
  if ((match = /^PATCH \/me\/events\/([^/]+)$/.exec(route))) {
    const e = mailbox.events.find((x) => x.id === match?.[1]);
    if (!e) return notFound();
    if (typeof input.subject === 'string') e.subject = input.subject;
    if (input.start?.dateTime) e.start = input.start.dateTime.replace(/\.\d+$/, '');
    if (input.end?.dateTime) e.end = input.end.dateTime.replace(/\.\d+$/, '');
    if (input.location?.displayName) e.location = input.location.displayName;
    return Response.json(event(e, user));
  }
  if (route === 'POST /me/events') {
    const time = (t) => String(t?.dateTime);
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
    return Response.json(event(e, user), { status: 201 });
  }
  if ((match = /^POST \/me\/events\/([^/]+)\/(accept|tentativelyAccept|decline)$/.exec(route))) {
    const e = mailbox.events.find((x) => x.id === match?.[1]);
    if (!e) return notFound();
    e.response = { accept: 'accepted', tentativelyAccept: 'tentativelyAccepted', decline: 'declined' }[match[2]];
    return new Response(null, { status: 202 });
  }
  return graphError(400, 'BadRequest', `The mock does not know ${route}.`);
}
