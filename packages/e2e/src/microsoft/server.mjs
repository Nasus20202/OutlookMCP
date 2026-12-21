// A standalone mock of Microsoft identity platform and Graph API, for the scenario tests.
// Runs as a plain Node.js HTTP server inside a Docker container. Implements the endpoints the
// OutlookMCP tools use: OAuth token flows and the Graph /me endpoints for mail, calendar and profile.
import { createServer } from 'node:http';
import { createHash, randomBytes } from 'node:crypto';

const LOGIN_HOST = 'login.microsoftonline.com';
const GRAPH_HOST = 'graph.microsoft.com';
const PORT = Number(process.env.PORT ?? 8080);

const token = (prefix) => `${prefix}-${randomBytes(12).toString('hex')}`;
const addr = (email, name) => ({ emailAddress: { address: email, ...(name && { name }) } });
const graphError = (status, code, message) => Response.json({ error: { code, message } }, { status });
const aadError = (error, description) =>
  Response.json({ error, error_description: description }, { status: 400 });

const USERS = [
  { name: 'Alice Example', email: 'alice@contoso.com' },
  { name: 'Bob Builder', email: 'bob@contoso.com' },
];

function seed(user) {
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

const textOf = (html) => html.replace(/<[^>]+>/g, '').trim();

const access = new Map();
const refresh = new Map();
const codes = new Map();
const devices = new Map();
const mailboxes = new Map(USERS.map((u) => [u.email, seed(u)]));
let nextId = 1;

function tokens(user) {
  const at = token('at');
  const rt = token('rt');
  access.set(at, user);
  refresh.set(rt, user);
  return Response.json({
    token_type: 'Bearer',
    access_token: at,
    refresh_token: rt,
    expires_in: 3600,
  });
}

function message(m) {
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

function event(e, user) {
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

function draft(mailbox, fields) {
  const d = {
    id: `AAMk-draft-${nextId++}`,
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

async function handleLogin(url, form) {
  // Test-only shortcut: reset all state between scenario files.
  if (url.pathname.endsWith('/scenario-reset')) {
    access.clear();
    refresh.clear();
    codes.clear();
    devices.clear();
    mailboxes.clear();
    for (const u of USERS) mailboxes.set(u.email, seed(u));
    nextId = 1;
    return Response.json({ reset: true });
  }
  // Test-only shortcut: issue tokens directly for scenario tests.
  if (url.pathname.endsWith('/scenario-token')) {
    const email = form.email ?? 'alice@contoso.com';
    const user = USERS.find((u) => u.email === email) ?? USERS[0];
    return tokens(user);
  }
  if (url.pathname.endsWith('/devicecode')) {
    const userCode = randomBytes(4).toString('hex').toUpperCase();
    const deviceCode = `${token('dc')}:${userCode}`;
    devices.set(deviceCode, null);
    return Response.json({
      device_code: deviceCode,
      user_code: userCode,
      verification_uri: 'https://microsoft.com/devicelogin',
      expires_in: 900,
      interval: 1,
    });
  }
  if (!url.pathname.endsWith('/token')) return new Response('Not found', { status: 404 });
  switch (form.grant_type) {
    case 'refresh_token': {
      const user = refresh.get(form.refresh_token ?? '');
      if (!user)
        return aadError('invalid_grant', 'AADSTS70008: The refresh token has expired or is invalid.');
      return tokens(user);
    }
    case 'authorization_code': {
      const pending = codes.get(form.code ?? '');
      codes.delete(form.code ?? '');
      if (!pending) return aadError('invalid_grant', 'AADSTS70000: The code is invalid or was already used.');
      const challenge = createHash('sha256')
        .update(form.code_verifier ?? '')
        .digest('base64url');
      if (challenge !== pending.challenge || form.redirect_uri !== pending.redirect)
        return aadError('invalid_grant', 'AADSTS501481: The code verifier does not match.');
      if (form.client_id !== pending.clientId)
        return aadError('invalid_grant', 'AADSTS70000: The code was issued to another client.');
      return tokens(pending.user);
    }
    case 'urn:ietf:params:oauth:grant-type:device_code': {
      const device = form.device_code ?? '';
      if (!devices.has(device)) return aadError('expired_token', 'AADSTS70020: expired');
      const user = devices.get(device);
      if (!user) return aadError('authorization_pending', 'AADSTS70016: pending');
      devices.delete(device);
      return tokens(user);
    }
    default:
      return aadError('unsupported_grant_type', 'AADSTS70003');
  }
}

async function handleGraph(request, url, path, body) {
  const bearer = /^Bearer (.+)$/.exec(request.headers.get('authorization') ?? '')?.[1] ?? '';
  const user = access.get(bearer);
  if (!user) return graphError(401, 'InvalidAuthenticationToken', 'Access token is empty or invalid.');
  const mailbox = mailboxes.get(user.email) ?? seed(user);
  const input = body ?? {};
  const recipients = (list) => (list ?? []).map((r) => r.emailAddress.address);
  const html = request.headers.get('prefer')?.includes('body-content-type="html"');
  const find = (id) => mailbox.messages.find((m) => m.id === id);
  const notFound = () =>
    graphError(404, 'ErrorItemNotFound', 'The specified object was not found in the store.');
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
      id: `AAMk-ev-${nextId++}`,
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
    e.response = { accept: 'accepted', tentativelyAccept: 'tentativelyAccepted', decline: 'declined' }[
      match[2]
    ];
    return new Response(null, { status: 202 });
  }
  return graphError(400, 'BadRequest', `The mock does not know ${route}.`);
}

const server = createServer(async (req, res) => {
  const url = new URL(req.url, `http://${req.headers.host}`);
  const chunks = [];
  for await (const chunk of req) chunks.push(chunk);
  const raw = Buffer.concat(chunks).toString();
  const isForm = req.headers['content-type']?.includes('x-www-form-urlencoded');
  const body = isForm ? Object.fromEntries(new URLSearchParams(raw)) : raw ? JSON.parse(raw) : undefined;

  // Determine which host this request is for, based on the Host header.
  const host = req.headers.host;
  const path = decodeURIComponent(url.pathname.replace(/^\/v1\.0/, ''));

  let response;
  if (host?.startsWith(LOGIN_HOST) || url.pathname.includes('oauth2')) {
    response = await handleLogin(url, body);
  } else if (host?.startsWith(GRAPH_HOST) || url.pathname.startsWith('/v1.0')) {
    response = await handleGraph({ method: req.method, headers: new Headers(req.headers) }, url, path, body);
  } else {
    response = new Response('Unknown host', { status: 502 });
  }

  res.writeHead(response.status, Object.fromEntries(response.headers));
  const text = await response.text();
  res.end(text);
});

server.listen(PORT, '0.0.0.0', () => {
  console.log(`Mock Microsoft Graph listening on port ${PORT}`);
});
