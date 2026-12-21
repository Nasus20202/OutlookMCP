import * as z from 'zod/v4';

import type { LogLevel } from './logger.ts';

const MIN_SECRET_LENGTH = 32;

const httpsUrl = z.url({ protocol: /^https$/ });

/** Every setting comes from the environment (`vars` in wrangler.jsonc, `TOKEN_SECRET` a secret); none has a default. */
const envSchema = z.object({
  TOKEN_SECRET: z.string().min(MIN_SECRET_LENGTH),
  MICROSOFT_CLIENT_ID: z.string().min(1),
  MICROSOFT_CLIENT_NAME: z.string().min(1),
  MICROSOFT_AUTHORIZE_URL: httpsUrl,
  MICROSOFT_TOKEN_URL: httpsUrl,
  MICROSOFT_DEVICE_CODE_URL: httpsUrl,
  // A loopback http(s) address, or a custom scheme such as msauth:// for a mobile client.
  MICROSOFT_REDIRECT_URI: z.url(),
  MICROSOFT_SCOPES: z
    .string()
    .transform((scopes) => scopes.split(/\s+/).filter(Boolean))
    .pipe(z.array(z.string()).min(1)),
  LOG_LEVEL: z.enum(['debug', 'info', 'warn', 'error']).default('info'),
});

export type Env = z.input<typeof envSchema>;

/** The public OAuth client users sign in to Microsoft with, and where its endpoints are. */
export interface MicrosoftClient {
  clientId: string;
  /** The app's name as Microsoft's consent screen shows it, so the setup page can say what to expect. */
  clientName: string;
  authorizeUrl: string;
  tokenUrl: string;
  deviceCodeUrl: string;
  /** Where Microsoft sends the browser after a sign-in: a loopback address or a custom scheme nothing listens on. */
  redirectUri: string;
  scopes: readonly string[];
}

export interface AppConfig {
  /** Key for every sealed value: sign-in handles, agent tokens and OAuth tokens (see `oauth/`). */
  tokenSecret: string;
  microsoft: MicrosoftClient;
  logLevel: LogLevel;
}

/** Reads and validates the Worker's environment bindings. Throws with a readable message when invalid. */
export function loadConfig(env: Partial<Record<keyof Env, string | undefined>>): AppConfig {
  const parsed = envSchema.safeParse(env);
  if (!parsed.success) throw new Error(`Invalid configuration: ${z.prettifyError(parsed.error)}`);
  const e = parsed.data;
  return {
    tokenSecret: e.TOKEN_SECRET,
    microsoft: {
      clientId: e.MICROSOFT_CLIENT_ID,
      clientName: e.MICROSOFT_CLIENT_NAME,
      authorizeUrl: e.MICROSOFT_AUTHORIZE_URL,
      tokenUrl: e.MICROSOFT_TOKEN_URL,
      deviceCodeUrl: e.MICROSOFT_DEVICE_CODE_URL,
      redirectUri: e.MICROSOFT_REDIRECT_URI,
      scopes: e.MICROSOFT_SCOPES,
    },
    logLevel: e.LOG_LEVEL,
  };
}
