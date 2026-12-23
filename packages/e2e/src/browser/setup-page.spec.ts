import { McpClient } from '@mcp-commons/e2e';
import type { ToolsResponse } from '@outlook-mcp/shared';
import type { Page } from '@playwright/test';

import { ALICE, BOB } from '../mock/microsoft.ts';
import { expect, test } from './fixtures.ts';
import { browserSignIn, deviceSignIn } from './signin.ts';

/** The page's clipboard, read in the browser (this package's types have no DOM). */
const readClipboard = (page: Page): Promise<string> =>
  page.evaluate(() =>
    (
      globalThis as unknown as { navigator: { clipboard: { readText(): Promise<string> } } }
    ).navigator.clipboard.readText(),
  );

test.describe('setup page', () => {
  test('shows the steps, the endpoint and the new look', async ({ page }) => {
    await page.goto('/');
    await expect(page).toHaveTitle('Outlook MCP');
    await expect(page.getByRole('heading', { level: 1 })).toHaveText('Outlook MCP');
    await expect(page.getByRole('heading', { name: 'Add it to your agent' })).toBeVisible();
    await expect(page.getByRole('heading', { name: 'What your agent can do' })).toBeVisible();
    await expect(page.getByText('Option A: sign in with OAuth (recommended)')).toBeVisible();
    await expect(page.locator('code', { hasText: '/mcp' }).first()).toHaveText(/\/mcp$/);
    await expect(page.locator('link[rel=icon]')).toHaveAttribute('href', '/favicon.svg');
  });

  test('lists every tool with what it may do, and expands them', async ({ page, request }) => {
    const { tools } = (await (await request.get('/api/tools')).json()) as ToolsResponse;
    await page.goto('/');
    await expect(page.getByText(`${tools.length} tools, loaded live from the server.`)).toBeVisible();
    await expect(page.locator('.tool-row')).toHaveCount(tools.length);
    const badge = (name: string) =>
      page
        .locator('.tool-row')
        .filter({ has: page.getByRole('heading', { name, exact: true }) })
        .locator('.badge');
    await expect(badge('send_message')).toHaveText('sends or deletes');
    await expect(badge('create_draft')).toHaveText('writes');
    await expect(badge('get_message')).toHaveText('read-only');

    await page.getByRole('button', { name: 'Expand all' }).click();
    await expect(page.locator('details.tool-row[open]')).toHaveCount(tools.length);
    await page.getByRole('button', { name: 'Collapse all' }).click();
    await expect(page.locator('details.tool-row[open]')).toHaveCount(0);
  });

  test('browser sign-in: the pasted address gives a token that works on the server', async ({
    page,
    stack,
  }) => {
    await page.goto('/');
    await browserSignIn(page, stack.network, ALICE);
    await expect(page.getByText(`✓ Signed in as ${ALICE.name} (${ALICE.email}).`)).toBeVisible();

    await page.getByRole('button', { name: 'Copy value' }).click();
    const header = await readClipboard(page);
    expect(header).toMatch(/^Bearer om1\./);
    const client = new McpClient(stack.worker, { Authorization: header });
    expect((await client.json<{ email: string }>('get_profile')).email).toBe(ALICE.email);

    // The token is masked until asked for.
    const shown = page.locator('code', { hasText: 'Authorization: Bearer' });
    await expect(shown).toContainText('•••');
    await page.getByRole('button', { name: 'Show' }).click();
    await expect(shown).toContainText(header.slice('Bearer '.length));
  });

  test('lets the user pick the sign-in app, and the page follows the choice', async ({ page }) => {
    await page.goto('/');
    await expect(page.getByRole('radio', { name: /Outlook/ })).toBeChecked();
    await expect(page.getByText('Microsoft will ask you to let')).toContainText('Microsoft Office');
    await page.getByRole('radio', { name: /Thunderbird/ }).check();
    await expect(page.getByText('Microsoft will ask you to let')).toContainText('Mozilla Thunderbird');

    await page
      .context()
      .route('https://login.microsoftonline.com/**', (route) =>
        route.fulfill({ contentType: 'text/html', body: '<title>Sign in</title>' }),
      );
    await page.getByRole('tab', { name: 'Browser sign-in' }).click();
    const popup = page.waitForEvent('popup');
    await page.getByRole('button', { name: 'Open Microsoft sign-in ↗' }).click();
    const signInPage = await popup;
    const url = new URL(signInPage.url());
    expect(url.searchParams.get('client_id')).toBe('e2e-thunderbird-client');
    expect(url.searchParams.get('redirect_uri')).toBe('http://localhost');
    await signInPage.close();
    await expect(page.getByLabel('Address after sign-in')).toHaveAttribute(
      'placeholder',
      'http://localhost?code=…',
    );
  });

  test('device-code sign-in: the page notices by itself when the user is done', async ({ page, stack }) => {
    await page.goto('/');
    await deviceSignIn(page, stack.network, BOB);
    await expect(page.getByText('Waiting for you to finish signing in…')).toBeVisible();
    await expect(page.getByText(`✓ Signed in as ${BOB.name}`)).toBeVisible({ timeout: 10_000 });
  });

  test('device-code sign-in: “Finish sign-in” checks right away, and says when not approved yet', async ({
    page,
    stack,
  }) => {
    await page.goto('/');
    await page.getByRole('button', { name: 'Get a sign-in code' }).click();
    const code = (await page.getByLabel('Sign-in code').textContent())?.trim() ?? '';
    // Before approval the button answers at once that it is not done yet.
    await page.getByRole('button', { name: 'Finish sign-in' }).click();
    await expect(page.getByText('Not approved yet')).toBeVisible();
    // The button waits one poll interval before it can be pressed again.
    await expect(page.getByRole('button', { name: 'Finish sign-in' })).toBeDisabled();
    stack.network.approveDevice(code, BOB);
    await expect(page.getByRole('button', { name: 'Finish sign-in' })).toBeEnabled({ timeout: 5_000 });
    await page.getByRole('button', { name: 'Finish sign-in' }).click();
    await expect(page.getByText(`✓ Signed in as ${BOB.name}`)).toBeVisible({ timeout: 10_000 });
  });

  test('explains a pasted address that is not from the sign-in', async ({ page }) => {
    await page.goto('/');
    await page
      .context()
      .route('https://login.microsoftonline.com/**', (route) => route.fulfill({ body: '' }));
    await page.getByRole('tab', { name: 'Browser sign-in' }).click();
    const popup = page.waitForEvent('popup');
    await page.getByRole('button', { name: 'Open Microsoft sign-in ↗' }).click();
    await (await popup).close();
    await page
      .getByLabel('Address after sign-in')
      .fill('https://login.microsoftonline.com/common/oauth2/nativeclient?code=abc&state=wrong');
    await page.getByRole('button', { name: 'Finish sign-in' }).click();
    await expect(page.getByRole('alert')).toContainText('belongs to another sign-in');
  });

  test('offers an agent prompt that links to llms.txt and never holds a token', async ({ page }) => {
    await page.goto('/');
    const prompt = page.locator('pre', { hasText: 'llms.txt' });
    await expect(prompt).toContainText('/mcp');
    await expect(prompt).not.toContainText('om1.');
    await page.getByRole('button', { name: 'Copy prompt' }).click();
    expect(await readClipboard(page)).toMatch(/\/llms\.txt[\s\S]*\/mcp/);
  });
});

test.describe('routing', () => {
  test('serves robots.txt and llms.txt as plain files', async ({ request }) => {
    const robots = await request.get('/robots.txt');
    expect(robots.headers()['content-type']).toContain('text/plain');
    expect(await robots.text()).toContain('Disallow: /mcp');
    expect(await (await request.get('/llms.txt')).text()).toContain('# Outlook MCP');
  });

  test('answers unknown pages with the not-found page, not indexed, and a way back', async ({ page }) => {
    await page.goto('/no/such/page');
    await expect(page).toHaveTitle('Page not found · Outlook MCP');
    await expect(page.locator('meta[name=robots]')).toHaveAttribute('content', 'noindex');
    await page.getByRole('link', { name: 'Back to setup' }).click();
    await expect(page).toHaveURL('/');
    await expect(page.getByRole('heading', { name: 'Add it to your agent' })).toBeVisible();
  });

  test('keeps API paths out of the single-page app: unknown API paths are JSON 404s', async ({ request }) => {
    const res = await request.get('/api/nope');
    expect(res.status()).toBe(404);
    expect(await res.json()).toEqual({ error: 'Not found' });
  });
});
