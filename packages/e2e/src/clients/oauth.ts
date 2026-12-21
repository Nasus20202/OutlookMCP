import { chromium } from '@playwright/test';

import { browserSignIn } from '../browser/signin.ts';
import { ALICE, type MockMicrosoft } from '../mock/microsoft.ts';

const AUTHORIZE_URL = /https?:\/\/\S+\/oauth\/authorize\?\S+/;

/** The authorization URL a client printed, once it has. */
export const authorizationUrl = (output: string): string | undefined => AUTHORIZE_URL.exec(output)?.[0];

/**
 * Plays the user: opens the authorization URL in a real browser, signs in to (the mock) Microsoft on the consent
 * page and allows access. The browser is then sent to the client's own callback server, which finishes the
 * sign-in; the page is done once that server has answered.
 */
export async function approveAuthorization(authorizeUrl: string, microsoft: MockMicrosoft): Promise<void> {
  const browser = await chromium.launch({
    ...(process.env.PLAYWRIGHT_CHROMIUM_PATH && { executablePath: process.env.PLAYWRIGHT_CHROMIUM_PATH }),
  });
  try {
    const page = await browser.newPage();
    await page.goto(authorizeUrl);
    await browserSignIn(page, microsoft, ALICE);
    await page.getByRole('button', { name: 'Allow access' }).click();
    // The consent page navigates away to the callback address, which is plain http on loopback.
    await page.waitForURL((url) => url.pathname.includes('callback'), { timeout: 15_000 });
  } finally {
    await browser.close();
  }
}
