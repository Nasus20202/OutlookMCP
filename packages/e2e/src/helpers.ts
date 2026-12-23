import { createHash } from 'node:crypto';

import type { RunningWorker } from '@mcp-commons/e2e';
import type { SignInResult } from '@outlook-mcp/shared';

import type { MockMicrosoft, MockUser } from './mock/microsoft.ts';

const json = (body: unknown): RequestInit => ({
  method: 'POST',
  headers: { 'Content-Type': 'application/json' },
  body: JSON.stringify(body),
});

/** Signs `user` in through the setup page's browser flow and returns what the page gets: the token and account. */
export async function signIn(
  worker: RunningWorker,
  microsoft: MockMicrosoft,
  user: MockUser,
): Promise<SignInResult> {
  const started = (await (await worker.fetch('/api/signin/redirect', json({}))).json()) as {
    authorizeUrl: string;
    handle: string;
  };
  const pasted = microsoft.signInAtAuthorizeUrl(started.authorizeUrl, user);
  const res = await worker.fetch(
    '/api/signin/redirect/finish',
    json({ handle: started.handle, url: pasted }),
  );
  if (res.status !== 200) throw new Error(`sign-in failed: ${res.status} ${await res.text()}`);
  return (await res.json()) as SignInResult;
}

export const postJson = (worker: RunningWorker, path: string, body: unknown) =>
  worker.fetch(path, json(body));

export const form = (fields: Record<string, string>): RequestInit => ({
  method: 'POST',
  headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
  body: new URLSearchParams(fields),
});

export const challengeOf = (verifier: string) => createHash('sha256').update(verifier).digest('base64url');
