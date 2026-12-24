import {
  type AppEnv,
  ConsentRejection,
  GrantError,
  oauthRoutes as sharedOauthRoutes,
} from '@mcp-commons/worker';
import type { Provider } from '@outlook-mcp/shared';
import type { Hono } from 'hono';
import * as z from 'zod/v4';

import type { Logger } from '../logger.ts';
import { TransportError } from '../microsoft/errors.ts';
import type { MicrosoftIdentity } from '../microsoft/identity.ts';
import type { Sealer } from '../oauth/sealer.ts';
import { codeSeal, credentialSeal, type Grant, refreshSeal, SealKind } from '../oauth/types.ts';

export { CONSENT_PATH, OAUTH_PATHS } from '@mcp-commons/worker';

/** The consent form field: the sealed token the setup page got from signing in to Microsoft. */
const consentFields = z.object({ token: z.string().min(1) });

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

  return sharedOauthRoutes<Grant, z.output<typeof consentFields>>({
    sealer,
    logger,
    consentFields,
    async verifyConsent({ token }) {
      const signedIn = await sealer.open(SealKind.Credential, token, credentialSeal);
      if (!signedIn) {
        throw new ConsentRejection('bad_token', 'The sign-in has expired or is not valid. Sign in again.');
      }
      return { grant: signedIn };
    },
    codeSeal,
    refreshSeal,
    buildCode: (grant, request) =>
      ({
        refreshToken: grant.refreshToken,
        provider: grant.provider,
        clientId: request.client_id,
        redirectUri: request.redirect_uri,
        challenge: request.code_challenge,
      }) satisfies z.input<typeof codeSeal>,
    clientIdOf: (decoded) => (decoded as z.output<typeof codeSeal> | z.output<typeof refreshSeal>).clientId,
    grantFromCode(decoded) {
      const { refreshToken, provider } = decoded as z.output<typeof codeSeal>;
      return { refreshToken, provider };
    },
    async grantFromRefresh(decoded) {
      const grant = decoded as z.output<typeof refreshSeal>;
      // Microsoft rotates refresh tokens: trade the old one so the grant keeps working beyond its 90 days, and so
      // a revoked sign-in fails here, where the client knows to ask the user again.
      try {
        const renewed = await identityFor(grant.provider).refresh(grant.refreshToken);
        return { refreshToken: renewed.refreshToken, provider: grant.provider };
      } catch (error) {
        // The identity client only throws IdentityError (refused) or TransportError (unreachable).
        const unreachable = error instanceof TransportError;
        throw new GrantError(
          unreachable ? 'temporarily_unavailable' : 'invalid_grant',
          (error as Error).message,
        );
      }
    },
  });
}
