import { Provider } from '@outlook-mcp/shared';
import * as z from 'zod/v4';

/** What each kind of sealed value contains. The kind is authenticated, so one cannot stand in for another. */
export const SealKind = {
  /** The token the setup page hands out for agents to send as a header. */
  Credential: 'credential',
  /** A device-code sign-in in progress. */
  Device: 'device',
  /** A browser sign-in in progress: its PKCE verifier and state. */
  Redirect: 'redirect',
  Client: 'client',
  Code: 'code',
  Access: 'access',
  Refresh: 'refresh',
} as const;

/** Which provider signed a user in; its refresh token is only valid with that provider's client. */
const provider = z.enum([Provider.Outlook, Provider.Thunderbird]);

/** The Microsoft refresh token every grant carries forward, and the provider that issued it. */
const grant = { refreshToken: z.string().min(1), provider };

export const credentialSeal = z.object(grant);

export const deviceSeal = z.object({ deviceCode: z.string().min(1), provider });

export const redirectSeal = z.object({
  verifier: z.string().min(43),
  state: z.string().min(1),
  provider,
});

/** A registered client: the redirect URIs it may use. Sealed into the client id itself. */
export const clientSeal = z.object({ redirectUris: z.array(z.string()).min(1) });

export const codeSeal = z.object({
  ...grant,
  clientId: z.string(),
  redirectUri: z.string(),
  challenge: z.string(),
});

export const accessSeal = z.object(grant);

export const refreshSeal = z.object({ ...grant, clientId: z.string() });

export type Grant = z.output<typeof accessSeal>;

/** Lifetimes in seconds. */
export const Lifetime = {
  Code: 60,
  /** A browser sign-in has this long to be pasted back. */
  Redirect: 15 * 60,
  Access: 12 * 60 * 60,
  /** Microsoft's own refresh tokens last 90 days, so a credential sealed with one cannot outlive that. */
  Credential: 90 * 24 * 60 * 60,
  Refresh: 90 * 24 * 60 * 60,
} as const;
