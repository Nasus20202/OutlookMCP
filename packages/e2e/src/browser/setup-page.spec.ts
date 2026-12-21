import type { ToolsResponse } from '@outlook-mcp/shared';
import type { Page } from '@playwright/test';

import { McpClient } from '../mcp.ts';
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
    await browserSignIn(page, stack.microsoft, ALICE);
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

  test('device-code sign-in: the page notices by itself when the user is done', async ({ page, stack }) => {
    await page.goto('/');
    await deviceSignIn(page, stack.microsoft, BOB);
    await expect(page.getByText('Waiting for you to finish signing in…')).toBeVisible();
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
      .fill('msauth://com.microsoft.office.outlook/fcg80qvoM1YMKJZibjBwQcDfOno%3D?code=abc&state=wrong');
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
