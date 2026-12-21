import { describe, expect, it, vi } from 'vitest';

import { createLogger } from '../logger.ts';
import { fakeMicrosoft, graphError, MS_ACCESS, type Responder } from '../test-utils.ts';
import { GraphError, TransportError } from './errors.ts';
import { GraphClient, mediaType, retryAfterMs, seg, shapeOf } from './graph.ts';

function setup(graph: Responder = () => ({ ok: 1 })) {
  const microsoft = fakeMicrosoft(graph);
  const logs: string[] = [];
  let tokenCalls = 0;
  const client = new GraphClient({
    fetch: microsoft.fetch,
    logger: createLogger('debug', (_l, line) => logs.push(line)),
    token: () => {
      tokenCalls++;
      return Promise.resolve(MS_ACCESS);
    },
  });
  return { client, calls: microsoft.calls, logs, tokenCalls: () => tokenCalls };
}

describe('GraphClient', () => {
  it('sends the access token, the query and the Prefer header', async () => {
    const { client, calls } = setup();
    expect(
      await client.get('/me/messages', { $top: 5, $select: 'id', skip: undefined }, ['a="b"', 'c']),
    ).toEqual({
      ok: 1,
    });
    const [call] = calls;
    expect(call?.url.href).toBe('https://graph.microsoft.com/v1.0/me/messages?%24top=5&%24select=id');
    expect(call?.headers.get('Authorization')).toBe(`Bearer ${MS_ACCESS}`);
    expect(call?.headers.get('Prefer')).toBe('a="b", c');
    expect(call?.headers.get('ConsistencyLevel')).toBeNull();
  });

  it('asks for eventual consistency when searching', async () => {
    const { client, calls } = setup();
    await client.get('/me/messages', { $search: '"x"' });
    expect(calls[0]?.headers.get('ConsistencyLevel')).toBe('eventual');
  });

  it('gets the token once per client', async () => {
    const { client, tokenCalls } = setup();
    await client.get('/me');
    await client.get('/me');
    expect(tokenCalls()).toBe(1);
  });

  it('sends JSON bodies and accepts an empty answer', async () => {
    const { client, calls } = setup(() => undefined);
    expect(await client.request('/me/messages/1/send', { method: 'POST', body: { a: 1 } })).toBeUndefined();
    expect(calls[0]?.method).toBe('POST');
    expect(calls[0]?.headers.get('Content-Type')).toBe('application/json');
    expect(calls[0]?.body).toEqual({ a: 1 });
  });

  it('only reaches paths under /me', async () => {
    const { client, calls } = setup();
    await expect(client.get('/users/someone@example.com/messages')).rejects.toThrow('outside /me');
    await expect(client.get('/meetings')).rejects.toThrow('outside /me');
    expect(calls).toHaveLength(0);
  });

  it('reports Graph errors with their code and message', async () => {
    const { client, logs } = setup(() =>
      graphError(404, 'ErrorItemNotFound', 'The specified object was not found.'),
    );
    const failure = client.get('/me/messages/AAMkAGI2THVSAAA%3D');
    await expect(failure).rejects.toThrow(GraphError);
    await expect(failure).rejects.toThrow('ErrorItemNotFound: The specified object was not found.');
    expect(logs.join('\n')).toContain('graph GET /me/messages/{id} 404');
    expect(logs.join('\n')).not.toContain('AAMkAGI2');
  });

  it.each([
    [401, 'InvalidAuthenticationToken', 'x', 'The Microsoft sign-in is no longer valid'],
    [403, 'ErrorAccessDenied', 'x', 'Access denied'],
    [403, 'Other', 'Nope', 'Other: Nope'],
  ])('explains HTTP %i %s', async (status, code, message, expected) => {
    await expect(setup(() => graphError(status, code, message)).client.get('/me')).rejects.toThrow(expected);
  });

  it('copes with an error body that is not JSON', async () => {
    const { client } = setup(() => new Response('<html>', { status: 503 }));
    await expect(client.get('/me')).rejects.toMatchObject({ status: 503, code: 'HTTP503' });
  });

  it('fails as a transport error when Graph is unreachable or answers nonsense', async () => {
    const down = setup(() => Promise.reject(new Error('offline')));
    await expect(down.client.get('/me')).rejects.toThrow(TransportError);
    expect(down.logs.join('\n')).toContain('"error":"transport"');
    await expect(setup(() => new Response('not json')).client.get('/me')).rejects.toThrow('not JSON');
  });

  it('downloads raw bytes with their type, within a limit', async () => {
    const { client } = setup(
      () => new Response('hello', { headers: { 'Content-Type': 'text/plain; charset=utf-8' } }),
    );
    const file = await client.bytes('/me/messages/1/attachments/2/$value', 100);
    expect(new TextDecoder().decode(file.bytes)).toBe('hello');
    expect(file.contentType).toBe('text/plain');
  });

  it('refuses a download over the limit, declared or not', async () => {
    const declared = setup(() => new Response('hello', { headers: { 'Content-Length': '5000' } }));
    await expect(declared.client.bytes('/me/x', 100)).rejects.toThrow('larger than 100 bytes');
    const undeclared = setup(() => new Response('x'.repeat(200)));
    await expect(undeclared.client.bytes('/me/x', 100)).rejects.toThrow('larger than 100 bytes');
  });

  it('reports a failed download as a Graph error', async () => {
    const { client } = setup(() => graphError(404, 'ErrorItemNotFound', 'gone'));
    await expect(client.bytes('/me/x', 100)).rejects.toThrow('ErrorItemNotFound: gone');
  });

  it('logs successes at debug with the method, shape and status only', async () => {
    const { client, logs } = setup();
    await client.get('/me/messages', { $search: '"secret words"' });
    expect(logs.join('\n')).toContain('graph GET /me/messages 200');
    expect(logs.join('\n')).not.toContain('secret');
  });
});

describe('seg', () => {
  it('encodes ids so they stay one segment', () => {
    expect(seg('a/b?c#d')).toBe('a%2Fb%3Fc%23d');
    expect(seg('AAMk=')).toBe('AAMk%3D');
  });

  it('refuses dot segments', () => {
    expect(() => seg('..')).toThrow('dot segment');
    expect(() => seg('.')).toThrow('dot segment');
  });
});

describe('shapeOf', () => {
  it('replaces ids but keeps fixed segments', () => {
    expect(shapeOf('/me/messages/AAMkAGI2THVSAAA%3D/attachments')).toBe('/me/messages/{id}/attachments');
    expect(shapeOf('/me/mailFolders/inbox/messages')).toBe('/me/mailFolders/inbox/messages');
    expect(shapeOf('/me/events/short')).toBe('/me/events/{id}');
    expect(shapeOf('/users/x')).toBe('/{id}/{id}');
  });
});

describe('Graph error messages', () => {
  it('falls back to the status when the error has no message', async () => {
    const { client } = setup(() => Response.json({ error: { code: 'Weird', message: '' } }, { status: 500 }));
    await expect(client.get('/me')).rejects.toThrow('Weird: Microsoft Graph returned HTTP 500');
  });
});

describe('mediaType', () => {
  it('keeps the type only', () => {
    expect(mediaType(' Text/Plain; charset=utf-8')).toBe('text/plain');
    expect(mediaType(null)).toBe('');
    expect(mediaType(undefined)).toBe('');
  });
});

describe('retries on throttling', () => {
  it('tries a throttled GET again after Retry-After, then succeeds', async () => {
    let calls = 0;
    const sleeps: number[] = [];
    const microsoft = fakeMicrosoft(() =>
      ++calls < 3 ? new Response('{}', { status: 429, headers: { 'Retry-After': '1' } }) : { ok: true },
    );
    const client = new GraphClient({
      fetch: microsoft.fetch,
      logger: createLogger('debug'),
      token: () => Promise.resolve(MS_ACCESS),
      sleep: (ms) => {
        sleeps.push(ms);
        return Promise.resolve();
      },
    });
    expect(await client.get('/me')).toEqual({ ok: true });
    expect(calls).toBe(3);
    expect(sleeps).toEqual([1000, 1000]);
  });

  it('gives up after the retries, and never retries a write', async () => {
    const throttled = () => new Response('{}', { status: 429 });
    const sleeps: number[] = [];
    const client = new GraphClient({
      fetch: fakeMicrosoft(throttled).fetch,
      logger: createLogger('debug'),
      token: () => Promise.resolve(MS_ACCESS),
      sleep: (ms) => {
        sleeps.push(ms);
        return Promise.resolve();
      },
    });
    await expect(client.get('/me')).rejects.toMatchObject({ status: 429 });
    expect(sleeps).toHaveLength(2);
    sleeps.length = 0;
    await expect(client.request('/me/sendMail', { method: 'POST', body: {} })).rejects.toMatchObject({
      status: 429,
    });
    expect(sleeps).toHaveLength(0);
  });

  it('waits a growing backoff when there is no Retry-After, capped', () => {
    expect(retryAfterMs(null, 0)).toBe(500);
    expect(retryAfterMs(null, 1)).toBe(1000);
    expect(retryAfterMs('60', 0)).toBe(3000);
    expect(retryAfterMs('soon', 0)).toBe(500);
  });

  it('waits for real when no sleep is injected', async () => {
    vi.useFakeTimers();
    try {
      let calls = 0;
      const client = new GraphClient({
        fetch: fakeMicrosoft(() => (++calls === 1 ? new Response('{}', { status: 503 }) : { ok: 1 })).fetch,
        logger: createLogger('debug'),
        token: () => Promise.resolve(MS_ACCESS),
      });
      const pending = client.get('/me');
      await vi.advanceTimersByTimeAsync(500);
      expect(await pending).toEqual({ ok: 1 });
    } finally {
      vi.useRealTimers();
    }
  });
});
