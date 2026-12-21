import { THUNDERBIRD_CLIENT_ID } from '@outlook-mcp/shared';
import * as z from 'zod/v4';

import type { LogLevel } from './logger.ts';

export const DEFAULT_TENANT = 'common';

const MIN_SECRET_LENGTH = 32;

const envSchema = z.object({
  TOKEN_SECRET: z.string().min(MIN_SECRET_LENGTH),
  MICROSOFT_TENANT: z
    .string()
    .regex(/^[\w.-]+$/)
    .default(DEFAULT_TENANT),
  MICROSOFT_CLIENT_ID: z.string().min(1).default(THUNDERBIRD_CLIENT_ID),
  LOG_LEVEL: z.enum(['debug', 'info', 'warn', 'error']).default('info'),
});

export interface AppConfig {
  /** Key for every sealed value: sign-in handles, agent tokens and OAuth tokens (see `oauth/`). */
  tokenSecret: string;
  /** Microsoft tenant to sign in to: `common` (any account), `organizations`, `consumers` or a tenant id. */
  tenant: string;
  /** The public Microsoft client the sign-in uses; Thunderbird's unless overridden. */
  clientId: string;
  logLevel: LogLevel;
}

/** Reads and validates the Worker's environment bindings. Throws with a readable message when invalid. */
export function loadConfig(
  env: Partial<Record<keyof z.input<typeof envSchema>, string | undefined>>,
): AppConfig {
  const parsed = envSchema.safeParse(env);
  if (!parsed.success) throw new Error(`Invalid configuration: ${z.prettifyError(parsed.error)}`);
  return {
    tokenSecret: parsed.data.TOKEN_SECRET,
    tenant: parsed.data.MICROSOFT_TENANT,
    clientId: parsed.data.MICROSOFT_CLIENT_ID,
    logLevel: parsed.data.LOG_LEVEL,
  };
}
