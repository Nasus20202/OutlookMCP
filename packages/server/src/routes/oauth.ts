import type { AuthorizeContextResponse, AuthorizeSubmitResponse } from '@outlook-mcp/shared';
import type { Provider } from '@outlook-mcp/shared';
import { Hono } from 'hono';
import { cors } from 'hono/cors';
import * as z from 'zod/v4';

import { limitBody } from '../http/body-limit.ts';
import type { AppEnv } from '../http/context.ts';
import { jsonError } from '../http/errors.ts';
import type { Logger } from '../logger.ts';
import { TransportError } from '../microsoft/errors.ts';
import type { MicrosoftIdentity } from '../microsoft/identity.ts';
import { pkceChallenge, timingSafeEqualText } from '../oauth/encoding.ts';
import type { Sealer } from '../oauth/sealer.ts';
import {
  clientSeal,
  codeSeal,
  credentialSeal,
  type Grant,
  Lifetime,
  refreshSeal,
  SealKind,
} from '../oauth/types.ts';

export const OAUTH_PATHS = {
  authorize: '/oauth/authorize',
  request: '/oauth/request',
  token: '/oauth/token',
  register: '/oauth/register',
  resourceMetadata: '/.well-known/oauth-protected-resource',
  serverMetadata: '/.well-known/oauth-authorization-server',
} as const;

const MAX_REDIRECT_URIS = 10;
/** Registration, consent and token requests are small forms or JSON; anything bigger is refused unread. */
const MAX_BODY_BYTES = 16 * 1024;
/** Where the consent screen lives: a page of the setup app, which the OAuth endpoints below feed. */
export const CONSENT_PATH = '/connect';

/** Redirect targets must be https, or plain http on the loopback interface (native and desktop clients). */
function isValidRedirectUri(raw: string): boolean {
  try {
    const url = new URL(raw);
    if (url.hash) return false;
    return url.protocol === 'https:' || (url.protocol === 'http:' && isLoopback(url.hostname));
  } catch {
    return false;
  }
}

const isLoopback = (host: string) => host === 'localhost' || host === '127.0.0.1' || host === '[::1]';

const registrationRequest = z.object({
  redirect_uris: z.array(z.string().refine(isValidRedirectUri)).min(1).max(MAX_REDIRECT_URIS),
  client_name: z.string().max(200).optional(),
});

const authorizeRequest = z.object({
  response_type: z.literal('code'),
  client_id: z.string().min(1),
  redirect_uri: z.string().min(1),
  code_challenge: z.string().regex(/^[\w-]{43,128}$/),
  code_challenge_method: z.literal('S256'),
  state: z.string().max(2048).optional(),
});
type AuthorizeRequest = z.output<typeof authorizeRequest>;

/** The consent form: the request, plus the token the page got from signing in to Microsoft. */
const consentSubmission = authorizeRequest.extend({ token: z.string().min(1) });

const tokenRequest = z.discriminatedUnion('grant_type', [
  z.object({
    grant_type: z.literal('authorization_code'),
    code: z.string().min(1),
    redirect_uri: z.string().min(1),
    code_verifier: z.string().regex(/^[\w.~-]{43,128}$/),
    client_id: z.string().optional(),
  }),
  z.object({
    grant_type: z.literal('refresh_token'),
    refresh_token: z.string().min(1),
    client_id: z.string().optional(),
  }),
]);

/** An RFC 6749 error response. */
class GrantError extends Error {
  override name = 'GrantError';
  readonly code: string;

  constructor(code: string, description: string) {
    super(description);
    this.code = code;
  }
}

/**
 * A minimal, stateless OAuth 2.1 authorization server for MCP clients that cannot send a static header
 * (e.g. ChatGPT). The "login" is signing in to Microsoft on the consent page; everything issued is a sealed blob
 * that carries the Microsoft refresh token, so nothing is stored. See `oauth/sealer.ts`.
 */
export function oauthRoutes(deps: {
  sealer: Sealer;
  identityFor: (provider: Provider) => MicrosoftIdentity;
  logger: Logger;
}): Hono<AppEnv> {
  const { sealer, identityFor, logger } = deps;
  const origin = (url: string) => new URL(url).origin;

  const openClient = async (clientId: string) => sealer.open(SealKind.Client, clientId, clientSeal);

  /**
   * Checks the client and redirect URI of an authorization request: the host to show, or why it is refused.
   * Those refusals must never redirect.
   */
  async function validateRequest(request: AuthorizeRequest): Promise<string | GrantError> {
    const client = await openClient(request.client_id);
    if (!client) return new GrantError('invalid_client', 'Unknown client. Remove and re-add the connector.');
    if (!client.redirectUris.includes(request.redirect_uri))
      return new GrantError('invalid_request', 'The redirect address is not registered for this client.');
    return new URL(request.redirect_uri).host;
  }

  async function issueTokens(grant: Grant, clientId: string) {
    return {
      access_token: await sealer.seal(SealKind.Access, grant, Lifetime.Access),
      token_type: 'Bearer',
      expires_in: Lifetime.Access,
      refresh_token: await sealer.seal(SealKind.Refresh, { ...grant, clientId }, Lifetime.Refresh),
    };
  }

  /** The tokens for a grant, or why it is refused. */
  async function redeem(body: z.output<typeof tokenRequest>) {
    if (body.grant_type === 'refresh_token') {
      const grant = await sealer.open(SealKind.Refresh, body.refresh_token, refreshSeal);
      if (!grant) return new GrantError('invalid_grant', 'The refresh token is invalid or expired');
      if (body.client_id && body.client_id !== grant.clientId)
        return new GrantError('invalid_grant', 'The refresh token was issued to another client');
      // Microsoft rotates refresh tokens: trade the old one so the grant keeps working beyond its 90 days, and so
      // a revoked sign-in fails here, where the client knows to ask the user again.
      try {
        const renewed = await identityFor(grant.provider).refresh(grant.refreshToken);
        return issueTokens({ refreshToken: renewed.refreshToken, provider: grant.provider }, grant.clientId);
      } catch (error) {
        // The identity client only throws IdentityError (refused) or TransportError (unreachable).
        const unreachable = error instanceof TransportError;
        return new GrantError(
          unreachable ? 'temporarily_unavailable' : 'invalid_grant',
          (error as Error).message,
        );
      }
    }

    const grant = await sealer.open(SealKind.Code, body.code, codeSeal);
    if (!grant) return new GrantError('invalid_grant', 'The authorization code is invalid or expired');
    if (body.redirect_uri !== grant.redirectUri || (body.client_id && body.client_id !== grant.clientId))
      return new GrantError('invalid_grant', 'The code was issued for a different client or redirect');
    if (!(await timingSafeEqualText(await pkceChallenge(body.code_verifier), grant.challenge)))
      return new GrantError('invalid_grant', 'PKCE verification failed');
    return issueTokens({ refreshToken: grant.refreshToken, provider: grant.provider }, grant.clientId);
  }

  return (
    new Hono<AppEnv>()
      .use('/.well-known/*', cors())
      .use(OAUTH_PATHS.register, cors())
      .use(OAUTH_PATHS.token, cors())
      .post('/oauth/*', limitBody(MAX_BODY_BYTES))
      // Clients may append the resource's path (RFC 9728 and RFC 8414), so `…/mcp` is served too.
      .on('GET', withSuffix(OAUTH_PATHS.resourceMetadata), (c) =>
        c.json(protectedResource(origin(c.req.url))),
      )
      .on('GET', withSuffix(OAUTH_PATHS.serverMetadata), (c) => c.json(serverMetadata(origin(c.req.url))))
      .post(OAUTH_PATHS.register, async (c) => {
        const parsed = registrationRequest.safeParse(await c.req.json().catch(() => undefined));
        if (!parsed.success) {
          logger.warn('oauth register rejected: invalid redirect_uris', { ...c.get('client') });
          return c.json(
            {
              error: 'invalid_redirect_uri',
              error_description: 'redirect_uris must be https (or loopback http) URLs',
            },
            400,
          );
        }
        const clientId = await sealer.seal(SealKind.Client, { redirectUris: parsed.data.redirect_uris });
        logger.info('oauth client registered', { ...c.get('client') });
        return c.json(
          {
            client_id: clientId,
            client_name: parsed.data.client_name,
            redirect_uris: parsed.data.redirect_uris,
            grant_types: ['authorization_code', 'refresh_token'],
            response_types: ['code'],
            token_endpoint_auth_method: 'none',
          },
          201,
          { 'Cache-Control': 'no-store' },
        );
      })
      // Clients send the user here; the consent screen itself is the setup app's /connect page.
      .get(OAUTH_PATHS.authorize, (c) => {
        c.header('Cache-Control', 'no-store');
        c.header('Referrer-Policy', 'no-referrer');
        return c.redirect(`${CONSENT_PATH}${new URL(c.req.url).search}`, 302);
      })
      // What the consent screen needs to show: who is asking. Also where a bad request is caught.
      .get(OAUTH_PATHS.request, async (c) => {
        c.header('Cache-Control', 'no-store');
        const parsed = authorizeRequest.safeParse(c.req.query());
        if (!parsed.success) return c.json(jsonError('Invalid authorization request.'), 400);
        const redirectHost = await validateRequest(parsed.data);
        if (redirectHost instanceof GrantError) return c.json(jsonError(redirectHost.message), 400);
        const body: AuthorizeContextResponse = { redirectHost };
        return c.json(body);
      })
      .post(OAUTH_PATHS.authorize, async (c) => {
        c.header('Cache-Control', 'no-store');
        const form = Object.fromEntries(
          Object.entries(await c.req.parseBody()).filter(([, v]) => typeof v === 'string'),
        );
        const parsed = consentSubmission.safeParse(form);
        if (!parsed.success) return c.json(jsonError('Invalid authorization request.'), 400);
        const { token, ...request } = parsed.data;

        const redirectHost = await validateRequest(request);
        if (redirectHost instanceof GrantError) return c.json(jsonError(redirectHost.message), 400);

        const signedIn = await sealer.open(SealKind.Credential, token, credentialSeal);
        if (!signedIn) {
          logger.warn('oauth consent rejected: bad_token', { ...c.get('client'), redirectHost });
          return c.json(jsonError('The sign-in has expired or is not valid. Sign in again.'), 400);
        }

        const code = await sealer.seal(
          SealKind.Code,
          {
            refreshToken: signedIn.refreshToken,
            provider: signedIn.provider,
            clientId: request.client_id,
            redirectUri: request.redirect_uri,
            challenge: request.code_challenge,
          } satisfies z.input<typeof codeSeal>,
          Lifetime.Code,
        );
        logger.info('oauth code issued', { ...c.get('client'), redirectHost });
        const target = new URL(request.redirect_uri);
        target.searchParams.set('code', code);
        if (request.state !== undefined) target.searchParams.set('state', request.state);
        const body: AuthorizeSubmitResponse = { redirectUrl: target.toString() };
        return c.json(body);
      })
      .post(OAUTH_PATHS.token, async (c) => {
        c.header('Cache-Control', 'no-store');
        const body = tokenRequest.safeParse(await c.req.parseBody());
        let grantType = '';
        let tokens: Awaited<ReturnType<typeof redeem>> = new GrantError(
          'invalid_request',
          'Missing or invalid parameters for this grant type',
        );
        if (body.success) {
          grantType = body.data.grant_type;
          tokens = await redeem(body.data);
        }
        if (tokens instanceof GrantError) {
          logger.warn(`oauth token rejected: ${tokens.code}`, { ...c.get('client'), reason: tokens.message });
          return c.json({ error: tokens.code, error_description: tokens.message }, 400);
        }
        logger.info(`oauth token issued (${grantType})`, { ...c.get('client') });
        return c.json(tokens);
      })
  );
}

const withSuffix = (path: string) => [path, `${path}/*`];

const protectedResource = (base: string) => ({
  resource: `${base}/mcp`,
  authorization_servers: [base],
  bearer_methods_supported: ['header'],
});

const serverMetadata = (base: string) => ({
  issuer: base,
  authorization_endpoint: `${base}${OAUTH_PATHS.authorize}`,
  token_endpoint: `${base}${OAUTH_PATHS.token}`,
  registration_endpoint: `${base}${OAUTH_PATHS.register}`,
  response_types_supported: ['code'],
  grant_types_supported: ['authorization_code', 'refresh_token'],
  code_challenge_methods_supported: ['S256'],
  token_endpoint_auth_methods_supported: ['none'],
});
