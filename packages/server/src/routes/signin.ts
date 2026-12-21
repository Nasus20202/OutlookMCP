import {
  type Account,
  type DevicePollResponse,
  type DeviceStartResponse,
  parseSignInRedirect,
  RedirectError,
  type RedirectStartResponse,
  type SignInResult,
} from '@outlook-mcp/shared';
import { Hono } from 'hono';
import * as z from 'zod/v4';

import { limitBody } from '../http/body-limit.ts';
import type { AppEnv } from '../http/context.ts';
import type { Logger } from '../logger.ts';
import { GraphClient } from '../microsoft/graph.ts';
import type { MicrosoftIdentity, TokenSet } from '../microsoft/identity.ts';
import { pkceChallenge, toBase64Url } from '../oauth/encoding.ts';
import type { Sealer } from '../oauth/sealer.ts';
import { deviceSeal, Lifetime, redirectSeal, SealKind } from '../oauth/types.ts';

export const SIGNIN_PATHS = {
  deviceStart: '/api/signin/device',
  devicePoll: '/api/signin/device/poll',
  redirectStart: '/api/signin/redirect',
  redirectFinish: '/api/signin/redirect/finish',
} as const;

const MAX_BODY_BYTES = 16 * 1024;

const handleBody = z.object({ handle: z.string().min(1).max(MAX_BODY_BYTES) });
const finishBody = handleBody.extend({ url: z.string().min(1).max(MAX_BODY_BYTES) });

const randomToken = (bytes: number) => toBase64Url(crypto.getRandomValues(new Uint8Array(bytes)));

const profile = z.object({
  displayName: z.string().nullish(),
  mail: z.string().nullish(),
  userPrincipalName: z.string().nullish(),
});

export interface SignInDeps {
  sealer: Sealer;
  /** Where Microsoft sends the browser after a browser sign-in. */
  redirectUri: string;
  identity: MicrosoftIdentity;
  fetch: typeof fetch;
  logger: Logger;
}

/** Turns a finished Microsoft sign-in into the token an agent sends, after reading whose account it is. */
export async function completeSignIn(deps: SignInDeps, tokens: TokenSet): Promise<SignInResult> {
  const graph = new GraphClient({
    fetch: deps.fetch,
    logger: deps.logger,
    token: () => Promise.resolve(tokens.accessToken),
  });
  const me = profile.parse(await graph.get('/me', { $select: 'displayName,mail,userPrincipalName' }));
  const email = me.mail ?? me.userPrincipalName ?? '';
  const account: Account = { name: me.displayName ?? email, email };
  const token = await deps.sealer.seal(
    SealKind.Credential,
    { refreshToken: tokens.refreshToken },
    Lifetime.Credential,
  );
  return { token, account };
}

/**
 * The two ways the setup page signs a user in to Microsoft with the public client. Both are stateless: what a
 * sign-in in progress needs (the device code, or the PKCE verifier and state) travels sealed in a `handle`.
 *
 * - Device code: the user types a short code at microsoft.com/devicelogin; the page polls until it is done.
 * - Browser redirect: the user signs in and Microsoft sends them to `MICROSOFT_REDIRECT_URI/?code=…`, which does not
 *   load; they paste that address back, and the code is redeemed with the verifier.
 */
export function signInRoutes(deps: SignInDeps): Hono<AppEnv> {
  const { sealer, identity, logger } = deps;
  const noStore = { 'Cache-Control': 'no-store' };

  return new Hono<AppEnv>()
    .post('/api/signin/*', limitBody(MAX_BODY_BYTES))
    .post(SIGNIN_PATHS.deviceStart, async (c) => {
      const device = await identity.startDeviceCode();
      const handle = await sealer.seal(SealKind.Device, { deviceCode: device.deviceCode }, device.expiresIn);
      logger.info('signin device started', { ...c.get('client') });
      return c.json<DeviceStartResponse>(
        {
          userCode: device.userCode,
          verificationUri: device.verificationUri,
          expiresIn: device.expiresIn,
          interval: device.interval,
          handle,
        },
        200,
        noStore,
      );
    })
    .post(SIGNIN_PATHS.devicePoll, async (c) => {
      const { handle } = handleBody.parse(await c.req.json().catch(() => undefined));
      const device = await sealer.open(SealKind.Device, handle, deviceSeal);
      if (!device) throw new RedirectError('This sign-in code has expired. Start again.');
      const outcome = await identity.pollDeviceCode(device.deviceCode);
      if ('pending' in outcome) return c.json<DevicePollResponse>({ status: 'pending' }, 200, noStore);
      const result = await completeSignIn(deps, outcome);
      logger.info('signin device completed', { ...c.get('client') });
      return c.json<DevicePollResponse>({ status: 'done', ...result }, 200, noStore);
    })
    .post(SIGNIN_PATHS.redirectStart, async (c) => {
      const verifier = randomToken(48);
      const state = randomToken(16);
      const handle = await sealer.seal(SealKind.Redirect, { verifier, state }, Lifetime.Redirect);
      const authorizeUrl = identity.authorizeUrl(await pkceChallenge(verifier), state);
      return c.json<RedirectStartResponse>({ authorizeUrl, handle }, 200, noStore);
    })
    .post(SIGNIN_PATHS.redirectFinish, async (c) => {
      const body = finishBody.parse(await c.req.json().catch(() => undefined));
      const pending = await sealer.open(SealKind.Redirect, body.handle, redirectSeal);
      if (!pending) throw new RedirectError('This sign-in has expired. Start again.');
      const { code, state } = parseSignInRedirect(body.url, deps.redirectUri);
      if (state !== pending.state)
        throw new RedirectError('That address belongs to another sign-in. Use the newest one.');
      const result = await completeSignIn(deps, await identity.redeemCode(code, pending.verifier));
      logger.info('signin redirect completed', { ...c.get('client') });
      return c.json<SignInResult>(result, 200, noStore);
    });
}
