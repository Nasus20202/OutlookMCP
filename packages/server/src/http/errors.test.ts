import type { AppEnv } from '@mcp-commons/worker';
import { RedirectError } from '@outlook-mcp/shared';
import { Hono } from 'hono';
import { describe, expect, it } from 'vitest';
import * as z from 'zod/v4';

import { createLogger } from '../logger.ts';
import { GraphError, IdentityError, TransportError } from '../microsoft/errors.ts';
import { errorHandler, HttpError } from './errors.ts';

function answer(error: Error) {
  const logs: string[] = [];
  const app = new Hono<AppEnv>()
    .use(async (c, next) => {
      c.set('client', { ip: '1.2.3.4' });
      await next();
    })
    .get('/x', () => {
      throw error;
    })
    .onError(errorHandler(createLogger('debug', (_l, line) => logs.push(line))));
  return { response: app.request('/x'), logs };
}

describe('errorHandler', () => {
  it.each([
    [new HttpError(401, 'nope', { 'WWW-Authenticate': 'Bearer' }), 401, 'nope'],
    [new HttpError(413, 'big'), 413, 'big'],
    [new HttpError(400, 'bad'), 400, 'bad'],
    [new RedirectError('paste again'), 400, 'paste again'],
    [new IdentityError('invalid_grant', 'sign in again'), 400, 'sign in again'],
    [z.object({ a: z.string() }).safeParse({}).error as z.ZodError, 400, 'Invalid request'],
    [new GraphError(503, 'x', 'down'), 502, 'x: down'],
    [new TransportError('unreachable'), 502, 'unreachable'],
  ])('answers %s with %i', async (error, status, message) => {
    const res = await answer(error).response;
    expect(res.status).toBe(status);
    expect(await res.json()).toEqual({ error: message });
  });

  it('logs refusals with the client, and keeps the header of a 401', async () => {
    const { response, logs } = answer(new HttpError(401, 'nope', { 'WWW-Authenticate': 'Bearer' }));
    expect((await response).headers.get('WWW-Authenticate')).toBe('Bearer');
    expect(logs.join('\n')).toContain('auth rejected: nope');
    expect(logs.join('\n')).toContain('1.2.3.4');
  });

  it('hides anything unexpected and logs it', async () => {
    const { response, logs } = answer(new Error('kaboom'));
    const res = await response;
    expect(res.status).toBe(500);
    expect(await res.json()).toEqual({ error: 'Internal error' });
    expect(logs.join('\n')).toContain('unhandled error');
  });
});
