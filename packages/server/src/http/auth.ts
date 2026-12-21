import { TOKEN_HEADER } from '@outlook-mcp/shared';

import type { Caller } from '../mcp.ts';
import { Sealer } from '../oauth/sealer.ts';
import { accessSeal, credentialSeal, SealKind } from '../oauth/types.ts';
import { HttpError } from './errors.ts';

const BEARER = /^bearer\s+(.+)$/i;

/** Extracts the credential from `Authorization: Bearer …`, falling back to `X-Outlook-Token`. */
export function tokenFrom(headers: Headers): string {
  const bearer = BEARER.exec(headers.get('Authorization') ?? '')?.[1];
  return (bearer ?? headers.get(TOKEN_HEADER) ?? '').trim();
}

export interface AuthOptions {
  sealer: Sealer;
  /** Where clients can discover how to sign in (RFC 9728); advertised on 401. */
  resourceMetadataUrl: string;
}

/**
 * Resolves who is calling. The credential is one this server sealed (the token from the setup page, or an OAuth
 * access token), which carries a Microsoft refresh token, or else a Microsoft Graph access token used as it is.
 * Throws HttpError when it is missing or no longer valid.
 */
export async function authenticate(headers: Headers, options: AuthOptions): Promise<Caller> {
  const { sealer } = options;
  const credential = tokenFrom(headers);
  if (!credential) throw unauthorized(options, 'Missing token: send "Authorization: Bearer <token>"');
  if (!Sealer.isSealed(credential)) return { kind: 'access', token: credential };

  const grant =
    (await sealer.open(SealKind.Access, credential, accessSeal)) ??
    (await sealer.open(SealKind.Credential, credential, credentialSeal));
  if (!grant) throw unauthorized(options, 'The token is invalid or expired', 'invalid_token');
  return { kind: 'refresh', token: grant.refreshToken, provider: grant.provider };
}

function unauthorized(options: AuthOptions, message: string, error?: string): HttpError {
  const params = [
    'realm="outlook-mcp"',
    `resource_metadata="${options.resourceMetadataUrl}"`,
    ...(error ? [`error="${error}"`] : []),
  ];
  return new HttpError(401, message, { 'WWW-Authenticate': `Bearer ${params.join(', ')}` });
}
