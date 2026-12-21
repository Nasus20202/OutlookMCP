import * as z from 'zod/v4';

import type { MicrosoftClient } from '../config.ts';
import type { Logger } from '../logger.ts';
import { IdentityError, TransportError } from './errors.ts';

const DEVICE_GRANT = 'urn:ietf:params:oauth:grant-type:device_code';

/** What a successful token request gives. Both tokens are secrets: never log them. */
export interface TokenSet {
  accessToken: string;
  refreshToken: string;
  /** Seconds the access token stays valid. */
  expiresIn: number;
}

export interface DeviceCode {
  deviceCode: string;
  userCode: string;
  verificationUri: string;
  expiresIn: number;
  interval: number;
}

/** A device-code sign-in the user has not finished yet; `slowDown` asks to poll less often. */
export interface DevicePending {
  pending: true;
  slowDown: boolean;
}

const tokenBody = z.object({
  access_token: z.string().min(1),
  refresh_token: z.string().min(1),
  expires_in: z.coerce.number(),
});

const deviceBody = z.object({
  device_code: z.string().min(1),
  user_code: z.string().min(1),
  verification_uri: z.string().min(1),
  expires_in: z.coerce.number(),
  interval: z.coerce.number().default(5),
});

const errorBody = z.object({ error: z.string(), error_description: z.string().optional() });

/** What each sign-in error means for the user. Anything else gets a generic message with Entra's code. */
const MESSAGES: Record<string, string> = {
  invalid_grant: 'The Microsoft sign-in has expired or was revoked. Sign in again.',
  expired_token: 'The code expired before the sign-in was finished. Start again.',
  authorization_declined: 'The sign-in was declined.',
  bad_verification_code: 'The sign-in code is not valid. Start again.',
  consent_required: 'Your organisation has to approve this app before you can use it.',
};

export interface IdentityOptions {
  fetch: typeof fetch;
  logger: Logger;
  client: MicrosoftClient;
}

/**
 * Talks to the Microsoft identity platform (Entra ID v2) as the public client the server is configured with
 * (`MICROSOFT_*` in wrangler.jsonc: Microsoft Graph Command Line Tools). Being a public client, it has no secret: PKCE protects the browser flow, and the
 * refresh token is the credential everything else is derived from.
 */
export class MicrosoftIdentity {
  readonly #fetch: typeof fetch;
  readonly #logger: Logger;
  readonly #client: MicrosoftClient;
  readonly #scope: string;

  constructor(options: IdentityOptions) {
    this.#fetch = options.fetch;
    this.#logger = options.logger;
    this.#client = options.client;
    this.#scope = options.client.scopes.join(' ');
  }

  /** Where to send the user's browser to sign in; Microsoft sends it back to the loopback address with a code. */
  authorizeUrl(challenge: string, state: string): string {
    const url = new URL(this.#client.authorizeUrl);
    const params = new URLSearchParams({
      client_id: this.#client.clientId,
      response_type: 'code',
      redirect_uri: this.#client.redirectUri,
      response_mode: 'query',
      scope: this.#scope,
      code_challenge: challenge,
      code_challenge_method: 'S256',
      state,
      prompt: 'select_account',
    });
    for (const [key, value] of params) url.searchParams.set(key, value);
    return url.toString();
  }

  async startDeviceCode(): Promise<DeviceCode> {
    const body = await this.#post(this.#client.deviceCodeUrl, { scope: this.#scope });
    const parsed = deviceBody.safeParse(body);
    if (!parsed.success) throw new TransportError('Microsoft sent an unexpected answer');
    const { device_code, user_code, verification_uri, expires_in, interval } = parsed.data;
    return {
      deviceCode: device_code,
      userCode: user_code,
      verificationUri: verification_uri,
      expiresIn: expires_in,
      interval,
    };
  }

  /** The tokens once the user has entered the code and signed in; until then, a pending marker. */
  async pollDeviceCode(deviceCode: string): Promise<TokenSet | DevicePending> {
    try {
      return await this.#token('device', { grant_type: DEVICE_GRANT, device_code: deviceCode });
    } catch (error) {
      if (
        error instanceof IdentityError &&
        (error.code === 'authorization_pending' || error.code === 'slow_down')
      )
        return { pending: true, slowDown: error.code === 'slow_down' };
      throw error;
    }
  }

  redeemCode(code: string, verifier: string): Promise<TokenSet> {
    return this.#token('code', {
      grant_type: 'authorization_code',
      code,
      code_verifier: verifier,
      redirect_uri: this.#client.redirectUri,
      scope: this.#scope,
    });
  }

  /** A fresh access token (and a newer refresh token) for a refresh token. */
  refresh(refreshToken: string): Promise<TokenSet> {
    return this.#token('refresh', {
      grant_type: 'refresh_token',
      refresh_token: refreshToken,
      scope: this.#scope,
    });
  }

  async #token(grant: string, fields: Record<string, string>): Promise<TokenSet> {
    const started = Date.now();
    try {
      const parsed = tokenBody.safeParse(await this.#post(this.#client.tokenUrl, fields));
      if (!parsed.success) throw new TransportError('Microsoft sent no refresh token');
      const { access_token, refresh_token, expires_in } = parsed.data;
      this.#logger.debug(`microsoft token ${grant} ok`, { grant, ok: true, ms: Date.now() - started });
      return { accessToken: access_token, refreshToken: refresh_token, expiresIn: expires_in };
    } catch (error) {
      const pending = error instanceof IdentityError && error.code === 'authorization_pending';
      if (!pending)
        this.#logger.warn(`microsoft token ${grant} failed`, {
          grant,
          ok: false,
          ms: Date.now() - started,
          error: error instanceof IdentityError ? error.code : 'transport',
          aadsts: error instanceof IdentityError ? error.aadsts : undefined,
        });
      throw error;
    }
  }

  /** Posts a form to an endpoint of the identity platform; a JSON error body becomes an IdentityError. */
  async #post(url: string, fields: Record<string, string>): Promise<unknown> {
    const send = this.#fetch;
    let response: Response;
    try {
      response = await send(url, {
        method: 'POST',
        headers: { 'Content-Type': 'application/x-www-form-urlencoded', Accept: 'application/json' },
        body: new URLSearchParams({ client_id: this.#client.clientId, ...fields }),
      });
    } catch {
      throw new TransportError('Could not reach Microsoft');
    }
    const body: unknown = await response.json().catch(() => undefined);
    if (response.ok) return body;
    const failure = errorBody.safeParse(body);
    if (!failure.success) throw new TransportError(`Microsoft returned HTTP ${response.status}`);
    throw identityError(failure.data.error, failure.data.error_description);
  }
}

/** Builds the error to show: a fixed message for known codes, else Entra's first sentence (it hides personal data). */
function identityError(code: string, description = ''): IdentityError {
  const aadsts = /AADSTS\d+/.exec(description)?.[0];
  const known = MESSAGES[aadsts === 'AADSTS65001' ? 'consent_required' : code];
  if (known) return new IdentityError(code, known, aadsts);
  const first = description.split(/\r?\n|Trace ID:/)[0]?.trim();
  return new IdentityError(
    code,
    `Microsoft refused the sign-in (${code})${first ? `: ${first}` : ''}`,
    aadsts,
  );
}
