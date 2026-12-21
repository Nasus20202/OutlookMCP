import type { Page } from '@playwright/test';

import type { MockMicrosoft, MockUser } from '../mock/microsoft.ts';

/**
 * Signs in on the page with the browser flow: the Microsoft page that opens is answered by a stub (it is
 * Microsoft's own page), the mock issues a code for `user`, and the address it would send the browser to is pasted
 * back, as a user would.
 */
export async function browserSignIn(page: Page, microsoft: MockMicrosoft, user: MockUser): Promise<void> {
  await page
    .context()
    .route('https://login.microsoftonline.com/**', (route) =>
      route.fulfill({ contentType: 'text/html', body: '<title>Sign in</title>' }),
    );
  await page.getByRole('tab', { name: 'Browser sign-in' }).click();
  const popup = page.waitForEvent('popup');
  await page.getByRole('button', { name: 'Open Microsoft sign-in ↗' }).click();
  const signInPage = await popup;
  const pasted = microsoft.signInAtAuthorizeUrl(signInPage.url(), user);
  await signInPage.close();
  await page.getByLabel('Address after sign-in').fill(pasted);
  await page.getByRole('button', { name: 'Finish sign-in' }).click();
}

/** Signs in with a device code: reads the code off the page and approves it at the mock, as the user would. */
export async function deviceSignIn(page: Page, microsoft: MockMicrosoft, user: MockUser): Promise<void> {
  await page.getByRole('tab', { name: 'Sign-in code' }).click();
  await page.getByRole('button', { name: 'Get a sign-in code' }).click();
  const code = (await page.getByLabel('Sign-in code').textContent())?.trim() ?? '';
  microsoft.approveDevice(code, user);
}
