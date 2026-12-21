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
/** How many times a throttled or briefly unavailable GET is tried again, and the longest wait between tries. */
const MAX_RETRIES = 2;
const MAX_RETRY_WAIT_MS = 3000;

export class GraphClient {
  readonly #fetch: typeof fetch;
  readonly #logger: Logger;
  readonly #tokenSource: TokenSource;
  readonly #sleep: (ms: number) => Promise<void>;
  #token: Promise<string> | undefined;

  constructor(options: {
    fetch: typeof fetch;
    logger: Logger;
    token: TokenSource;
    /** Waits between retries; replaced in tests. */
    sleep?: (ms: number) => Promise<void>;
  }) {
    this.#fetch = options.fetch;
    this.#logger = options.logger;
    this.#tokenSource = options.token;
    this.#sleep = options.sleep ?? ((ms) => new Promise<void>((resolve) => setTimeout(resolve, ms)));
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

  /**
   * Sends one request. A GET that Graph throttles (429) or that hits a transient 503 is tried again after the
   * Retry-After it asks for (capped), since Workers share egress addresses and are throttled often.
   */
  async #send(path: string, options: GraphRequest, accept: string): Promise<Response> {
    const method = options.method ?? 'GET';
    for (let attempt = 0; ; attempt++) {
      const response = await this.#sendOnce(path, options, accept);
      const retryable = response.status === 429 || response.status === 503;
      if (!retryable || method !== 'GET' || attempt >= MAX_RETRIES) return response;
      const wait = retryAfterMs(response.headers.get('Retry-After'), attempt);
      await response.body?.cancel();
      this.#logger.debug(`graph ${method} ${shapeOf(path)} ${response.status}, retrying`, {
        method,
        path: shapeOf(path),
        status: response.status,
        attempt: attempt + 1,
      });
      await this.#sleep(wait);
    }
  }

  async #sendOnce(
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

/** How long to wait before a retry: the Retry-After header (seconds), else growing backoff, capped. */
export function retryAfterMs(header: string | null, attempt: number): number {
  const seconds = Number(header);
  const ms = Number.isFinite(seconds) && seconds > 0 ? seconds * 1000 : 500 * 2 ** attempt;
  return Math.min(ms, MAX_RETRY_WAIT_MS);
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
