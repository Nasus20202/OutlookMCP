import type { SignInResult } from '@outlook-mcp/shared';

import type { Session } from './types/session';

export const session: Session = $state({ token: '', account: undefined });

/** Keeps a finished sign-in for the other steps of the page. */
export function signedIn(result: SignInResult): void {
  session.token = result.token;
  session.account = result.account;
}
