import {
  type Account,
  type DevicePollResponse,
  type DeviceStartResponse,
  parseSignInRedirect,
  Provider,
  RedirectError,
  type RedirectStartResponse,
  type SignInResult,
} from '@outlook-mcp/shared';
import { Hono } from 'hono';
import * as z from 'zod/v4';

import { limitBody } from '../http/body-limit.ts';
import type { AppEnv } from '../http/context.ts';
import type { Logger } from '../logger.ts';
import { GraphError } from '../microsoft/errors.ts';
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

const providerField = z.enum([Provider.Outlook, Provider.Thunderbird]);
const startBody = z.object({ provider: providerField.optional() });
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
  identityFor: (provider: Provider) => MicrosoftIdentity;
  /** Where Microsoft sends the browser for a provider. */
  redirectUriFor: (provider: Provider) => string;
  /** The providers this server is configured with. */
  providers: readonly Provider[];
  defaultProvider: Provider;
  fetch: typeof fetch;
  logger: Logger;
}

/**
 * Whose account the sign-in is for, from the access token's own claims (`name`, `upn`/`unique_name`/`preferred_username`).
 * Used only when Graph cannot be asked (it throttles Workers' shared addresses); it is display information, and the
 * token came straight from Microsoft over TLS.
 */
export function claimsAccount(accessToken: string): Account {
  const payload = accessToken.split('.')[1];
  if (!payload) return { name: '', email: '' };
  try {
    const claims = JSON.parse(atob(payload.replaceAll('-', '+').replaceAll('_', '/'))) as Record<
      string,
      unknown
    >;
    const email = [claims.upn, claims.unique_name, claims.preferred_username].find(
      (v): v is string => typeof v === 'string' && v !== '',
    );
    const name = typeof claims.name === 'string' && claims.name !== '' ? claims.name : (email ?? '');
    return { name, email: email ?? '' };
  } catch {
    return { name: '', email: '' };
  }
}

/** Turns a finished Microsoft sign-in into the token an agent sends, after reading whose account it is. */
export async function completeSignIn(
  deps: SignInDeps,
  provider: Provider,
  tokens: TokenSet,
): Promise<SignInResult> {
  const graph = new GraphClient({
    fetch: deps.fetch,
    logger: deps.logger,
    token: () => Promise.resolve(tokens.accessToken),
  });
  let account: Account;
  try {
    const me = profile.parse(await graph.get('/me', { $select: 'displayName,mail,userPrincipalName' }));
    const email = me.mail ?? me.userPrincipalName ?? '';
    account = { name: me.displayName ?? email, email };
  } catch (error) {
    // Graph throttled us even after retries: the sign-in itself worked, so finish with the token's claims.
    if (!(error instanceof GraphError && error.status === 429)) throw error;
    deps.logger.warn('signin: graph throttled, using token claims for the account', { provider });
    account = claimsAccount(tokens.accessToken);
  }
  const token = await deps.sealer.seal(
    SealKind.Credential,
    { refreshToken: tokens.refreshToken, provider },
    Lifetime.Credential,
  );
  return { token, account };
}

/** The provider a start request asks for, or the default. Rejects one this server is not configured with. */
function providerFrom(body: unknown, deps: SignInDeps): Provider {
  const parsed = startBody.safeParse(body ?? {});
  if (!parsed.success) throw new RedirectError('Unknown sign-in provider.');
  const provider = parsed.data.provider ?? deps.defaultProvider;
  if (!deps.providers.includes(provider)) throw new RedirectError('Unknown sign-in provider.');
  return provider;
}

/**
 * The two ways the setup page signs a user in to Microsoft with a public client. Both are stateless: what a
 * sign-in in progress needs (the device code, or the PKCE verifier and state, and the provider) travels sealed in
 * a `handle`.
 *
 * - Device code: the user types a short code at microsoft.com/devicelogin; the page polls until it is done.
 * - Browser redirect: the user signs in and Microsoft sends them to the provider's redirect URI with a code,
 *   which does not load; they paste that address back, and the code is redeemed with the verifier.
 */
export function signInRoutes(deps: SignInDeps): Hono<AppEnv> {
  const { sealer, identityFor, logger } = deps;
  const noStore = { 'Cache-Control': 'no-store' };

  return new Hono<AppEnv>()
    .post('/api/signin/*', limitBody(MAX_BODY_BYTES))
    .post(SIGNIN_PATHS.deviceStart, async (c) => {
      const provider = providerFrom(await c.req.json().catch(() => undefined), deps);
      const device = await identityFor(provider).startDeviceCode();
      const handle = await sealer.seal(
        SealKind.Device,
        { deviceCode: device.deviceCode, provider },
        device.expiresIn,
      );
      logger.info('signin device started', { ...c.get('client'), provider });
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
      const outcome = await identityFor(device.provider).pollDeviceCode(device.deviceCode);
      if ('pending' in outcome) return c.json<DevicePollResponse>({ status: 'pending' }, 200, noStore);
      const result = await completeSignIn(deps, device.provider, outcome);
      logger.info('signin device completed', { ...c.get('client'), provider: device.provider });
      return c.json<DevicePollResponse>({ status: 'done', ...result }, 200, noStore);
    })
    .post(SIGNIN_PATHS.redirectStart, async (c) => {
      const provider = providerFrom(await c.req.json().catch(() => undefined), deps);
      const verifier = randomToken(48);
      const state = randomToken(16);
      const handle = await sealer.seal(SealKind.Redirect, { verifier, state, provider }, Lifetime.Redirect);
      const authorizeUrl = identityFor(provider).authorizeUrl(await pkceChallenge(verifier), state);
      return c.json<RedirectStartResponse>({ authorizeUrl, handle }, 200, noStore);
    })
    .post(SIGNIN_PATHS.redirectFinish, async (c) => {
      const body = finishBody.parse(await c.req.json().catch(() => undefined));
      const pending = await sealer.open(SealKind.Redirect, body.handle, redirectSeal);
      if (!pending) throw new RedirectError('This sign-in has expired. Start again.');
      const identity = identityFor(pending.provider);
      const { code, state } = parseSignInRedirect(body.url, deps.redirectUriFor(pending.provider));
      if (state !== pending.state)
        throw new RedirectError('That address belongs to another sign-in. Use the newest one.');
      const result = await completeSignIn(
        deps,
        pending.provider,
        await identity.redeemCode(code, pending.verifier),
      );
      logger.info('signin redirect completed', { ...c.get('client'), provider: pending.provider });
      return c.json<SignInResult>(result, 200, noStore);
    });
}
