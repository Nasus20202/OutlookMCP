import { approveAuthorization as approve, authorizationUrl } from '@mcp-commons/e2e';

import { browserSignIn } from '../browser/signin.ts';
import { ALICE, type MockMicrosoft } from '../mock/microsoft.ts';

export { authorizationUrl };

/**
 * Plays the user: opens the authorization URL in a real browser, signs in to (the mock) Microsoft on the consent
 * page and allows access.
 */
export const approveAuthorization = (authorizeUrl: string, microsoft: MockMicrosoft): Promise<void> =>
  approve(authorizeUrl, (page) => browserSignIn(page, microsoft, ALICE));
