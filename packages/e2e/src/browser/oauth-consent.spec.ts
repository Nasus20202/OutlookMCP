import { createHash } from 'node:crypto';

import { McpClient, type Stack } from '@mcp-commons/e2e';
import type { Page } from '@playwright/test';

import { ALICE, type MockMicrosoft } from '../mock/microsoft.ts';
import { expect, test } from './fixtures.ts';
import { browserSignIn, deviceSignIn } from './signin.ts';

const VERIFIER = 'b'.repeat(64);
/** Where the connector would receive the code: a loopback address, which OAuth allows over plain http. */
const CALLBACK_PATH = '/connector/callback';

/** Registers a client and starts an authorization for it, as a connector does. */
async function startAuthorization(
  page: Page,
  stack: Stack<MockMicrosoft>,
  redirectUri = `${stack.url}${CALLBACK_PATH}`,
) {
  const registered = await page.request.post('/oauth/register', {
    data: { redirect_uris: [`${stack.url}${CALLBACK_PATH}`], client_name: 'Browser test' },
  });
  const { client_id } = (await registered.json()) as { client_id: string };
  const params = new URLSearchParams({
    response_type: 'code',
    client_id,
    redirect_uri: redirectUri,
    code_challenge: createHash('sha256').update(VERIFIER).digest('base64url'),
    code_challenge_method: 'S256',
    state: 'browser-state',
  });
  await page.goto(`/oauth/authorize?${params.toString()}`);
  return { clientId: client_id, redirectUri: `${stack.url}${CALLBACK_PATH}` };
}

async function redeem(page: Page, url: URL, clientId: string, redirectUri: string): Promise<string> {
  const tokens = await page.request.post('/oauth/token', {
    form: {
      grant_type: 'authorization_code',
      code: url.searchParams.get('code') ?? '',
      redirect_uri: redirectUri,
      code_verifier: VERIFIER,
      client_id: clientId,
    },
  });
  expect(tokens.status()).toBe(200);
  return ((await tokens.json()) as { access_token: string }).access_token;
}

test('a user signs in to Microsoft on the consent page and the connector gets working tokens', async ({
  page,
  stack,
}) => {
  const { clientId, redirectUri } = await startAuthorization(page, stack);
  await expect(page).toHaveTitle('Connect · Outlook MCP');
  await expect(page.getByText('127.0.0.1').first()).toBeVisible();
  await expect(page.getByRole('button', { name: 'Allow access' })).toBeDisabled();

  await browserSignIn(page, stack.network, ALICE);
  await expect(page.getByText(`✓ Signed in as ${ALICE.name}`)).toBeVisible();
  await page.getByRole('button', { name: 'Allow access' }).click();
  await page.waitForURL(`**${CALLBACK_PATH}?*`);
  const url = new URL(page.url());
  expect(url.searchParams.get('state')).toBe('browser-state');

  const access = await redeem(page, url, clientId, redirectUri);
  expect((await McpClient.bearer(stack.worker, access).json<{ email: string }>('get_profile')).email).toBe(
    ALICE.email,
  );
});

test('works with a device-code sign-in too', async ({ page, stack }) => {
  await startAuthorization(page, stack);
  await deviceSignIn(page, stack.network, ALICE);
  await expect(page.getByRole('button', { name: 'Allow access' })).toBeEnabled({ timeout: 10_000 });
  await page.getByRole('button', { name: 'Allow access' }).click();
  await page.waitForURL(`**${CALLBACK_PATH}?*`);
});

test('shows an error page, and never redirects, for an unregistered redirect address', async ({
  page,
  stack,
}) => {
  await startAuthorization(page, stack, 'https://attacker.example/cb');
  await expect(page.getByRole('heading', { name: 'Cannot connect' })).toBeVisible();
  await expect(page.getByRole('alert')).toContainText('not registered');
  expect(new URL(page.url()).pathname).toBe('/connect');
});

test('cannot be framed by another site, and asks search engines not to index it', async ({ page, stack }) => {
  const res = await page.request.get('/connect');
  expect(res.headers()['content-security-policy']).toContain("frame-ancestors 'none'");
  expect(res.headers()['x-robots-tag']).toBe('noindex');
  await startAuthorization(page, stack);
  await expect(page.locator('meta[name=robots]')).toHaveAttribute('content', 'noindex');
});
