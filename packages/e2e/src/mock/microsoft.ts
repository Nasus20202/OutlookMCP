/**
 * A stand-in for Microsoft: the identity platform (device code, authorization code with PKCE, refresh) and the
 * Graph endpoints the tools use, with one in-memory mailbox per user. It keeps to Microsoft's behaviour where the
 * Worker depends on it: refresh tokens rotate, an authorization code is redeemed once and only with the right
 * verifier, `$search` needs `ConsistencyLevel`, and Graph errors are JSON with an error code.
 */
import { createHash, randomBytes } from 'node:crypto';

export interface MockUser {
  name: string;
  email: string;
}

export const ALICE: MockUser = { name: 'Alice Example', email: 'alice@contoso.com' };
export const BOB: MockUser = { name: 'Bob Builder', email: 'bob@contoso.com' };

interface Message {
  id: string;
  folder: string;
  subject: string;
  from: string;
  to: string[];
  cc: string[];
  body: string;
  bodyType: 'Text' | 'HTML';
  received: string;
  isRead: boolean;
  isDraft: boolean;
  importance: string;
  categories: string[];
  attachments: { id: string; name: string; contentType: string; content: string }[];
}

interface CalendarEvent {
  id: string;
  subject: string;
  start: string;
  end: string;
  location: string;
  attendees: string[];
  organizer: string;
  response: string;
}

interface Mailbox {
  messages: Message[];
  events: CalendarEvent[];
  sent: Message[];
}

/** A request that reached the mock, as tests look at it. */
export interface RecordedRequest {
  method: string;
  url: URL;
  host: 'login' | 'graph' | 'other';
  /** Graph path without `/v1.0`, ids decoded. */
  path: string;
  authorization: string | null;
  body: unknown;
}

const LOGIN_HOST = 'login.microsoftonline.com';
const GRAPH_HOST = 'graph.microsoft.com';

const token = (prefix: string) => `${prefix}-${randomBytes(12).toString('hex')}`;
const addr = (email: string, name?: string) => ({ emailAddress: { address: email, ...(name && { name }) } });
const graphError = (status: number, code: string, message: string) =>
  Response.json({ error: { code, message } }, { status });
const aadError = (error: string, description: string) =>
  Response.json({ error, error_description: description }, { status: 400 });

function seed(user: MockUser): Mailbox {
  return {
    messages: [
      {
        id: 'AAMk-msg-report',
        folder: 'inbox',
        subject: 'Quarterly report',
        from: BOB.email,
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
        cc: [BOB.email],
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
        organizer: BOB.email,
        response: 'notResponded',
      },
    ],
    sent: [],
  };
}

const textOf = (html: string) => html.replace(/<[^>]+>/g, '').trim();

export class MockMicrosoft {
  readonly requests: RecordedRequest[] = [];
  readonly users: MockUser[];
  /** Mailboxes by user email; rebuilt on reset. */
  mailboxes = new Map<string, Mailbox>();
  /** Access and refresh tokens that are valid, with their owner. */
  readonly #access = new Map<string, MockUser>();
  readonly #refresh = new Map<string, MockUser>();
  /** Authorization codes waiting to be redeemed: owner and PKCE challenge. */
  readonly #codes = new Map<
    string,
    { user: MockUser; challenge: string; redirect: string; clientId: string }
  >();
  /** Device codes: their owner once the user has signed in, null while pending. */
  readonly #devices = new Map<string, MockUser | null>();
  #nextId = 1;

  constructor(users: MockUser[] = [ALICE, BOB]) {
    this.users = users;
    this.reset();
  }

  reset(): void {
    this.requests.length = 0;
    this.#access.clear();
    this.#refresh.clear();
    this.#codes.clear();
    this.#devices.clear();
    this.mailboxes = new Map(this.users.map((u) => [u.email, seed(u)]));
  }

  /** A refresh token for `user`, as if they had signed in before. */
  issueRefreshToken(user: MockUser): string {
    const refresh = token('rt');
    this.#refresh.set(refresh, user);
    return refresh;
  }

  /** Whose access token an `Authorization` header carries, if it is one this mock issued. */
  ownerOf(authorization: string | null): MockUser | undefined {
    return this.#access.get(/^Bearer (.+)$/.exec(authorization ?? '')?.[1] ?? '');
  }

  /** Revokes every token of `user`, as signing out everywhere does. */
  revoke(user: MockUser): void {
    for (const map of [this.#access, this.#refresh]) for (const [k, v] of map) if (v === user) map.delete(k);
  }

  /** What the user's browser gets after signing in at the authorize URL: the loopback address with a code. */
  signInAtAuthorizeUrl(authorizeUrl: string, user: MockUser): string {
    const url = new URL(authorizeUrl);
    const code = token('code');
    const redirect = url.searchParams.get('redirect_uri') ?? '';
    this.#codes.set(code, {
      user,
      challenge: url.searchParams.get('code_challenge') ?? '',
      redirect,
      clientId: url.searchParams.get('client_id') ?? '',
    });
    const sep = redirect.includes('?') ? '&' : '?';
    return `${redirect}${sep}code=${code}&state=${url.searchParams.get('state')}&session_state=x`;
  }

  /** The user enters the device code shown to them and signs in. */
  approveDevice(userCode: string, user: MockUser): void {
    for (const key of this.#devices.keys()) if (key.endsWith(`:${userCode}`)) this.#devices.set(key, user);
  }

  readonly fetch = async (request: Request): Promise<Response> => {
    const url = new URL(request.url);
    const raw = await request.text();
    const isForm = request.headers.get('Content-Type')?.includes('x-www-form-urlencoded');
    const body: unknown = isForm
      ? Object.fromEntries(new URLSearchParams(raw))
      : raw
        ? JSON.parse(raw)
        : undefined;
    const host = url.host === LOGIN_HOST ? 'login' : url.host === GRAPH_HOST ? 'graph' : 'other';
    const path = decodeURIComponent(url.pathname.replace(/^\/v1\.0/, ''));
    this.requests.push({
      method: request.method,
      url,
      host,
      path,
      authorization: request.headers.get('Authorization'),
      body,
    });
    if (host === 'login') return this.#login(url, body as Record<string, string>);
    if (host === 'graph') return this.#graph(request, url, path, body);
    return new Response('Unknown host', { status: 502 });
  };

  #tokens(user: MockUser): Response {
    const access = token('at');
    const refresh = token('rt');
    this.#access.set(access, user);
    this.#refresh.set(refresh, user);
    return Response.json({
      token_type: 'Bearer',
      access_token: access,
      refresh_token: refresh,
      expires_in: 3600,
    });
  }

  #login(url: URL, form: Record<string, string>): Response {
    if (url.pathname.endsWith('/devicecode')) {
      const userCode = randomBytes(4).toString('hex').toUpperCase();
      const deviceCode = `${token('dc')}:${userCode}`;
      this.#devices.set(deviceCode, null);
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
        const user = this.#refresh.get(form.refresh_token ?? '');
        if (!user)
          return aadError('invalid_grant', 'AADSTS70008: The refresh token has expired or is invalid.');
        // Microsoft rotates refresh tokens, but the old one keeps working until it expires.
        return this.#tokens(user);
      }
      case 'authorization_code': {
        const pending = this.#codes.get(form.code ?? '');
        this.#codes.delete(form.code ?? '');
        if (!pending)
          return aadError('invalid_grant', 'AADSTS70000: The code is invalid or was already used.');
        const challenge = createHash('sha256')
          .update(form.code_verifier ?? '')
          .digest('base64url');
        if (challenge !== pending.challenge || form.redirect_uri !== pending.redirect)
          return aadError('invalid_grant', 'AADSTS501481: The code verifier does not match.');
        if (form.client_id !== pending.clientId)
          return aadError('invalid_grant', 'AADSTS70000: The code was issued to another client.');
        return this.#tokens(pending.user);
      }
      case 'urn:ietf:params:oauth:grant-type:device_code': {
        const device = form.device_code ?? '';
        if (!this.#devices.has(device)) return aadError('expired_token', 'AADSTS70020: expired');
        const user = this.#devices.get(device);
        if (!user) return aadError('authorization_pending', 'AADSTS70016: pending');
        this.#devices.delete(device);
        return this.#tokens(user);
      }
      default:
        return aadError('unsupported_grant_type', 'AADSTS70003');
    }
  }

  #message(m: Message) {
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

  #event(e: CalendarEvent, user: MockUser) {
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

  #draft(mailbox: Mailbox, fields: Partial<Message>): Message {
    const draft: Message = {
      id: `AAMk-draft-${this.#nextId++}`,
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
    mailbox.messages.push(draft);
    return draft;
  }

  #graph(request: Request, url: URL, path: string, body: unknown): Response {
    const bearer = /^Bearer (.+)$/.exec(request.headers.get('Authorization') ?? '')?.[1] ?? '';
    const user = this.#access.get(bearer);
    if (!user) return graphError(401, 'InvalidAuthenticationToken', 'Access token is empty or invalid.');
    const mailbox = this.mailboxes.get(user.email) ?? seed(user);
    const input = (body ?? {}) as Record<string, unknown>;
    const recipients = (list: unknown) =>
      ((list as { emailAddress: { address: string } }[] | undefined) ?? []).map(
        (r) => r.emailAddress.address,
      );
    const html = request.headers.get('Prefer')?.includes('body-content-type="html"');
    const find = (id: string | undefined) => mailbox.messages.find((m) => m.id === id);
    const notFound = () =>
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
      if (search !== null && request.headers.get('ConsistencyLevel') !== 'eventual')
        return graphError(400, 'BadRequest', 'Search requires the ConsistencyLevel header.');
      const words = (search ?? '').replace(/"/g, '').toLowerCase().split(/\s+/).filter(Boolean);
      const found = mailbox.messages
        .filter((m) => match?.[1] === undefined || m.folder === match[1])
        .filter((m) =>
          words.every((w) => `${m.subject} ${textOf(m.body)} ${m.from}`.toLowerCase().includes(w)),
        )
        .filter((m) => !url.searchParams.get('$filter')?.includes('isRead eq false') || !m.isRead)
        .sort((a, b) => b.received.localeCompare(a.received));
      return Response.json({ value: found.map((m) => this.#message(m)) });
    }
    if ((match = /^GET \/me\/messages\/([^/]+)$/.exec(route))) {
      const m = find(match[1]);
      if (!m) return notFound();
      const content = html || m.bodyType === 'Text' ? m.body : textOf(m.body);
      return Response.json({ ...this.#message(m), body: { contentType: html ? 'html' : 'text', content } });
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
      const draft = this.#draft(mailbox, {
        subject: typeof input.subject === 'string' ? input.subject : '',
        body: String((input.body as { content?: string } | undefined)?.content ?? ''),
        to: recipients(input.toRecipients),
        cc: recipients(input.ccRecipients),
        from: user.email,
      });
      return Response.json(this.#message(draft), { status: 201 });
    }
    if ((match = /^POST \/me\/messages\/([^/]+)\/(createReply|createReplyAll|createForward)$/.exec(route))) {
      const original = find(match[1]);
      if (!original) return notFound();
      const forward = match[2] === 'createForward';
      const draft = this.#draft(mailbox, {
        subject: `${forward ? 'FW' : 'RE'}: ${original.subject}`,
        body: `${typeof input.comment === 'string' ? input.comment : ''}\n\n-----\n${textOf(original.body)}`,
        to: forward ? recipients(input.toRecipients) : [original.from],
        cc: match[2] === 'createReplyAll' ? original.cc : [],
        from: user.email,
      });
      return Response.json(this.#message(draft), { status: 201 });
    }
    if ((match = /^PATCH \/me\/messages\/([^/]+)$/.exec(route))) {
      const m = find(match[1]);
      if (!m) return notFound();
      if (typeof input.subject === 'string') m.subject = input.subject;
      if (input.isRead !== undefined) m.isRead = Boolean(input.isRead);
      if (input.toRecipients !== undefined) m.to = recipients(input.toRecipients);
      if (input.body !== undefined) m.body = String((input.body as { content: string }).content);
      if (input.categories !== undefined) m.categories = input.categories as string[];
      return Response.json(this.#message(m));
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
      const message = input.message as Record<string, unknown>;
      mailbox.sent.push({
        ...this.#draft(mailbox, {
          subject: String(message.subject),
          to: recipients(message.toRecipients),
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
      return Response.json(this.#message(m), { status: 201 });
    }
    if (route === 'GET /me/calendarView') {
      const start = url.searchParams.get('startDateTime') ?? '';
      const end = url.searchParams.get('endDateTime') ?? '';
      if (!start || !end)
        return graphError(400, 'ErrorInvalidParameter', 'startDateTime and endDateTime are required.');
      const inRange = mailbox.events.filter((e) => `${e.start}Z` < end && `${e.end}Z` > start);
      return Response.json({ value: inRange.map((e) => this.#event(e, user)) });
    }
    if ((match = /^GET \/me\/events\/([^/]+)$/.exec(route))) {
      const e = mailbox.events.find((x) => x.id === match?.[1]);
      return e ? Response.json(this.#event(e, user)) : notFound();
    }
    if (route === 'POST /me/events') {
      const time = (t: unknown) => String((t as { dateTime: string }).dateTime);
      const e: CalendarEvent = {
        id: `AAMk-ev-${this.#nextId++}`,
        subject: String(input.subject),
        start: time(input.start),
        end: time(input.end),
        location: String((input.location as { displayName?: string } | undefined)?.displayName ?? ''),
        attendees: recipients(input.attendees),
        organizer: user.email,
        response: 'organizer',
      };
      mailbox.events.push(e);
      return Response.json(this.#event(e, user), { status: 201 });
    }
    if ((match = /^POST \/me\/events\/([^/]+)\/(accept|tentativelyAccept|decline)$/.exec(route))) {
      const e = mailbox.events.find((x) => x.id === match?.[1]);
      if (!e) return notFound();
      e.response = { accept: 'accepted', tentativelyAccept: 'tentativelyAccepted', decline: 'declined' }[
        match[2] as 'accept'
      ];
      return new Response(null, { status: 202 });
    }
    return graphError(400, 'BadRequest', `The mock does not know ${route}.`);
  }
}
