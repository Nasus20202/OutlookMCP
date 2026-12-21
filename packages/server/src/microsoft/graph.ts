import type { Logger } from '../logger.ts';
import { GraphError, TransportError } from './errors.ts';

export const GRAPH_BASE = 'https://graph.microsoft.com/v1.0';

export type Query = Record<string, string | number | boolean | undefined>;

export interface GraphRequest {
  method?: 'GET' | 'POST' | 'PATCH' | 'DELETE' | undefined;
  query?: Query | undefined;
  body?: unknown;
  /** `Prefer` header values, such as `outlook.body-content-type="text"`. */
  prefer?: string[] | undefined;
}

/** Supplies a Graph access token; called at most once per client, on its first request. */
export type TokenSource = () => Promise<string>;

/**
 * One path segment from a caller-supplied id. Encoded, and never `.` or `..` (which URL parsing would resolve), so
 * an id can never reach outside the resource it names.
 */
export function seg(id: string): string {
  if (/^\.+$/.test(id)) throw new Error('An id cannot be a dot segment');
  return encodeURIComponent(id);
}

const PATH = /^\/me(?:\/|$)/;

/**
 * Microsoft Graph, as the signed-in user. Every path is under `/me`: the server acts on one mailbox, never
 * someone else's. Log lines carry the method, the path's shape (ids replaced) and the status, never ids,
 * query values, bodies or results.
 */
export class GraphClient {
  readonly #fetch: typeof fetch;
  readonly #logger: Logger;
  readonly #tokenSource: TokenSource;
  #token: Promise<string> | undefined;

  constructor(options: { fetch: typeof fetch; logger: Logger; token: TokenSource }) {
    this.#fetch = options.fetch;
    this.#logger = options.logger;
    this.#tokenSource = options.token;
  }

  get<T = unknown>(path: string, query?: Query, prefer?: string[]): Promise<T> {
    return this.request<T>(path, { query, prefer });
  }

  /** A raw body, such as an attachment's `$value`, refused when larger than `maxBytes`. */
  async bytes(path: string, maxBytes: number): Promise<{ bytes: Uint8Array; contentType: string }> {
    const response = await this.#send(path, { method: 'GET' }, '*/*');
    if (!response.ok) throw await this.#failure(response, 'GET', path);
    const declared = Number(response.headers.get('Content-Length'));
    if (declared > maxBytes) {
      await response.body?.cancel();
      throw new TransportError(`The file is larger than ${maxBytes} bytes`);
    }
    const bytes = new Uint8Array(await response.arrayBuffer());
    if (bytes.byteLength > maxBytes) throw new TransportError(`The file is larger than ${maxBytes} bytes`);
    const contentType = mediaType(response.headers.get('Content-Type'));
    return { bytes, contentType };
  }

  async request<T = unknown>(path: string, options: GraphRequest = {}): Promise<T> {
    const method = options.method ?? 'GET';
    const response = await this.#send(path, options, 'application/json');
    const text = await response.text();
    if (!response.ok) throw this.#fail(response.status, text, method, path);
    if (text === '') return undefined as T;
    try {
      return JSON.parse(text) as T;
    } catch {
      throw new TransportError('Microsoft Graph sent a body that is not JSON');
    }
  }

  async #failure(response: Response, method: string, path: string): Promise<GraphError> {
    return this.#fail(response.status, await response.text(), method, path);
  }

  #fail(status: number, text: string, method: string, path: string): GraphError {
    const error = graphError(status, text);
    this.#logger.warn(`graph ${method} ${shapeOf(path)} ${status}`, {
      method,
      path: shapeOf(path),
      status,
      ok: false,
      error: error.code,
    });
    return error;
  }

  async #send(
    path: string,
    { method = 'GET', query, body, prefer }: GraphRequest,
    accept: string,
  ): Promise<Response> {
    if (!PATH.test(path)) throw new Error(`Graph path outside /me: ${shapeOf(path)}`);
    const url = new URL(`${GRAPH_BASE}${path}`);
    for (const [key, value] of Object.entries(query ?? {}))
      if (value !== undefined) url.searchParams.set(key, String(value));

    this.#token ??= this.#tokenSource();
    const headers: Record<string, string> = {
      Authorization: `Bearer ${await this.#token}`,
      Accept: accept,
    };
    if (body !== undefined) headers['Content-Type'] = 'application/json';
    if (prefer?.length) headers.Prefer = prefer.join(', ');
    // $search on messages needs this header; it is harmless elsewhere.
    if (query?.$search !== undefined) headers.ConsistencyLevel = 'eventual';

    const started = Date.now();
    const fields = { method, path: shapeOf(path) };
    const send = this.#fetch;
    let response: Response;
    try {
      response = await send(url, {
        method,
        headers,
        ...(body !== undefined && { body: JSON.stringify(body) }),
      });
    } catch {
      this.#logger.warn(`graph ${method} ${fields.path} failed`, {
        ...fields,
        ok: false,
        error: 'transport',
      });
      throw new TransportError('Could not reach Microsoft Graph');
    }
    if (response.ok)
      this.#logger.debug(`graph ${method} ${fields.path} ${response.status}`, {
        ...fields,
        status: response.status,
        ok: true,
        ms: Date.now() - started,
      });
    return response;
  }
}

/** `text/plain; charset=utf-8` → `text/plain`; empty when there is none. */
export const mediaType = (header: string | null | undefined): string =>
  (header ?? '').replace(/;.*$/s, '').trim().toLowerCase();

/** Every fixed word of a path the tools use. Anything else in a path is an id or a name the caller chose. */
const PATH_WORDS = new Set([
  'me',
  'messages',
  'mailFolders',
  'childFolders',
  'attachments',
  '$value',
  'createReply',
  'createReplyAll',
  'createForward',
  'send',
  'sendMail',
  'move',
  'calendar',
  'calendars',
  'calendarView',
  'events',
  'accept',
  'tentativelyAccept',
  'decline',
  'cancel',
  'getSchedule',
  'contacts',
  'mailboxSettings',
  'inbox',
  'drafts',
  'sentitems',
  'deleteditems',
  'archive',
  'junkemail',
  'outbox',
]);

/** A path with its ids replaced, safe to log: `/me/messages/{id}/attachments`. */
export function shapeOf(path: string): string {
  return path
    .split('/')
    .map((part, i) => (i === 0 || PATH_WORDS.has(part) ? part : '{id}'))
    .join('/');
}

function graphError(status: number, text: string): GraphError {
  let code = `HTTP${status}`;
  let message = `Microsoft Graph returned HTTP ${status}`;
  try {
    const body = JSON.parse(text) as { error?: { code?: unknown; message?: unknown } };
    if (typeof body.error?.code === 'string') code = body.error.code;
    if (typeof body.error?.message === 'string' && body.error.message) message = body.error.message;
  } catch {
    // not JSON; the status says enough
  }
  if (status === 401) message = 'The Microsoft sign-in is no longer valid. Sign in again.';
  if (status === 403 && code === 'ErrorAccessDenied')
    message = 'Access denied: the account or its organisation does not allow this.';
  return new GraphError(status, code, message);
}
