import type { SignInResult } from '@outlook-mcp/shared';

import { fetchConfig } from './api';
import type { Session } from './types/session';

export const session: Session = $state({ token: '', account: undefined, config: undefined });

/** Keeps a finished sign-in for the other steps of the page. */
export function signedIn(result: SignInResult): void {
  session.token = result.token;
  session.account = result.account;
}

/** Loads which app users sign in with and where they land, once. */
export async function loadConfig(): Promise<void> {
  session.config ??= await fetchConfig();
}
