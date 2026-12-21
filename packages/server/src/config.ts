import { Provider, PROVIDERS } from '@outlook-mcp/shared';
import * as z from 'zod/v4';

import type { LogLevel } from './logger.ts';

const MIN_SECRET_LENGTH = 32;

const httpsUrl = z.url({ protocol: /^https$/ });

const scopes = z
  .string()
  .transform((value) => value.split(/\s+/).filter(Boolean))
  .pipe(z.array(z.string()).min(1));

/** The settings of one public OAuth client, from `MICROSOFT_<PROVIDER>_*` vars. */
const clientSchema = z.object({
  CLIENT_ID: z.string().min(1),
  AUTHORIZE_URL: httpsUrl,
  TOKEN_URL: httpsUrl,
  DEVICE_CODE_URL: httpsUrl,
  // A loopback http(s) address, or a custom scheme such as msauth:// for a mobile client.
  REDIRECT_URI: z.url(),
  SCOPES: scopes,
});

/** Every setting comes from the environment (`vars` in wrangler.jsonc, `TOKEN_SECRET` a secret); none has a default. */
const envSchema = z.object({
  TOKEN_SECRET: z.string().min(MIN_SECRET_LENGTH),
  MICROSOFT_DEFAULT_PROVIDER: z.enum([Provider.Outlook, Provider.Thunderbird]).default(Provider.Outlook),
  MICROSOFT_OUTLOOK_CLIENT_ID: clientSchema.shape.CLIENT_ID,
  MICROSOFT_OUTLOOK_AUTHORIZE_URL: clientSchema.shape.AUTHORIZE_URL,
  MICROSOFT_OUTLOOK_TOKEN_URL: clientSchema.shape.TOKEN_URL,
  MICROSOFT_OUTLOOK_DEVICE_CODE_URL: clientSchema.shape.DEVICE_CODE_URL,
  MICROSOFT_OUTLOOK_REDIRECT_URI: clientSchema.shape.REDIRECT_URI,
  MICROSOFT_OUTLOOK_SCOPES: clientSchema.shape.SCOPES,
  MICROSOFT_THUNDERBIRD_CLIENT_ID: clientSchema.shape.CLIENT_ID,
  MICROSOFT_THUNDERBIRD_AUTHORIZE_URL: clientSchema.shape.AUTHORIZE_URL,
  MICROSOFT_THUNDERBIRD_TOKEN_URL: clientSchema.shape.TOKEN_URL,
  MICROSOFT_THUNDERBIRD_DEVICE_CODE_URL: clientSchema.shape.DEVICE_CODE_URL,
  MICROSOFT_THUNDERBIRD_REDIRECT_URI: clientSchema.shape.REDIRECT_URI,
  MICROSOFT_THUNDERBIRD_SCOPES: clientSchema.shape.SCOPES,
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

/** A provider users can sign in with: its client, and what the setup page shows for it. */
export interface ProviderConfig extends MicrosoftClient {
  id: Provider;
  /** Short name the page shows. */
  label: string;
  /** When to pick it. */
  note: string;
}

export interface AppConfig {
  /** Key for every sealed value: sign-in handles, agent tokens and OAuth tokens (see `oauth/`). */
  tokenSecret: string;
  /** The providers users may sign in with, in the order the setup page offers them. */
  providers: readonly ProviderConfig[];
  /** The provider used when a caller does not choose one. */
  defaultProvider: Provider;
  logLevel: LogLevel;
}

/** Reads and validates the Worker's environment bindings. Throws with a readable message when invalid. */
export function loadConfig(env: Partial<Record<keyof Env, string | undefined>>): AppConfig {
  const parsed = envSchema.safeParse(env);
  if (!parsed.success) throw new Error(`Invalid configuration: ${z.prettifyError(parsed.error)}`);
  const e = parsed.data;
  const providers = PROVIDERS.map((info): ProviderConfig => {
    const prefix = `MICROSOFT_${info.id.toUpperCase()}_`;
    const pick = (key: string) => e[`${prefix}${key}` as keyof typeof e] as string;
    return {
      id: info.id,
      label: info.label,
      clientName: info.clientName,
      note: info.note,
      clientId: pick('CLIENT_ID'),
      authorizeUrl: pick('AUTHORIZE_URL'),
      tokenUrl: pick('TOKEN_URL'),
      deviceCodeUrl: pick('DEVICE_CODE_URL'),
      redirectUri: pick('REDIRECT_URI'),
      scopes: e[`${prefix}SCOPES` as keyof typeof e] as string[],
    };
  });
  return {
    tokenSecret: e.TOKEN_SECRET,
    providers,
    defaultProvider: e.MICROSOFT_DEFAULT_PROVIDER,
    logLevel: e.LOG_LEVEL,
  };
}
