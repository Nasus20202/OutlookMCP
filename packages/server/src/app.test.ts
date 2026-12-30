import { tokenFingerprint } from '@mcp-commons/worker';
import { describe, expect, it } from 'vitest';

import { callTool, credentialFor, MCP_HEADERS, readReply, rpc, setup, toolJson } from './app-test-utils.ts';
import { Sealer } from './oauth/sealer.ts';
import { SealKind } from './oauth/types.ts';
import {
  graphError,
  MS_ACCESS,
  MS_REFRESH,
  TEST_CLIENT,
  TEST_SECRET,
  testConfig,
  tokenReply,
} from './test-utils.ts';
import { ToolName } from './tools/names.ts';

const me = { displayName: 'Ann Example', mail: 'ann@example.com' };

describe('client identification in logs', () => {
  it('logs the MCP client announced at initialize, with the User-Agent', async () => {
    const { app, logs } = setup();
    await rpc(
      app,
      'initialize',
      {
        protocolVersion: '2025-06-18',
        capabilities: {},
        clientInfo: { name: 'claude-code', version: '2.0.1' },
      },
      { 'User-Agent': 'claude-code/2.0.1' },
    );
    const lines = logs.map((l) => JSON.parse(l) as Record<string, unknown>);
    expect(lines.find((l) => l.msg === '[mcp] client initialized')).toMatchObject({
      clientName: 'claude-code',
      clientVersion: '2.0.1',
      userAgent: 'claude-code/2.0.1',
    });
  });

  it('does not log a client for requests other than initialize', async () => {
    const { app, logs } = setup();
    await rpc(app, 'tools/list');
    expect(logs.join('\n')).not.toContain('[mcp] client initialized');
  });
});

describe('/mcp authentication', () => {
  it('rejects requests without a token and points at the OAuth metadata', async () => {
    const { app } = setup();
    const res = await readReply(
      await app.request('https://mcp.example/mcp', { method: 'POST', headers: MCP_HEADERS, body: '{}' }),
    );
    expect(res.status).toBe(401);
    expect(res.headers.get('WWW-Authenticate')).toBe(
      'Bearer realm="outlook-mcp", resource_metadata="https://mcp.example/.well-known/oauth-protected-resource/mcp"',
    );
    expect(res.body.error).toMatch(/Missing token/);
  });

  it('rejects a sealed token that is broken or expired, saying so', async () => {
    const { app, microsoft } = setup();
    const res = await rpc(app, 'tools/list', undefined, { Authorization: 'Bearer om1.garbage' });
    expect(res.status).toBe(401);
    expect(res.headers.get('WWW-Authenticate')).toContain('error="invalid_token"');
    expect(microsoft.calls).toHaveLength(0);
  });

  it('accepts X-Outlook-Token as an alternative', async () => {
    const { app } = setup();
    const res = await rpc(app, 'tools/list', undefined, {
      Authorization: '',
      'X-Outlook-Token': await credentialFor(),
    });
    expect(res.status).toBe(200);
  });

  it('trades the sealed refresh token for an access token only when a tool needs Graph', async () => {
    const { app, microsoft } = setup(() => me);
    await rpc(app, 'tools/list');
    expect(microsoft.calls).toHaveLength(0);

    await callTool(app, ToolName.GetProfile);
    const [refresh, ...graph] = microsoft.calls;
    expect(refresh?.body).toMatchObject({ grant_type: 'refresh_token', refresh_token: MS_REFRESH });
    expect(graph.every((c) => c.headers.get('Authorization') === `Bearer ${MS_ACCESS}`)).toBe(true);
  });

  it('refuses a credential for a provider this server is not configured with', async () => {
    const { app, logs } = setup(() => me, undefined, testConfig({ providers: [TEST_CLIENT] }));
    const res = await callTool(
      app,
      ToolName.GetProfile,
      {},
      {
        Authorization: `Bearer ${await credentialFor(MS_REFRESH, 'thunderbird')}`,
      },
    );
    expect(res.body.result).toMatchObject({ isError: true, content: [{ text: 'Internal error' }] });
    expect(logs.join('\n')).toContain('No sign-in configured for thunderbird');
  });

  it('trades the refresh token with the provider that issued it', async () => {
    const { app, microsoft } = setup(() => me);
    await callTool(
      app,
      ToolName.GetProfile,
      {},
      { Authorization: `Bearer ${await credentialFor(MS_REFRESH, 'thunderbird')}` },
    );
    expect(microsoft.calls[0]?.body).toMatchObject({ client_id: 'other-client', refresh_token: MS_REFRESH });
  });

  it('accepts an OAuth access token issued by this server', async () => {
    const { app, microsoft } = setup(() => me);
    const access = await new Sealer(TEST_SECRET).seal(
      SealKind.Access,
      { refreshToken: 'oauth-refresh', provider: 'outlook' },
      60,
    );
    await callTool(app, ToolName.GetProfile, {}, { Authorization: `Bearer ${access}` });
    expect(microsoft.calls[0]?.body).toMatchObject({ refresh_token: 'oauth-refresh' });
  });

  it('passes a raw Graph access token straight through', async () => {
    const { app, microsoft } = setup(() => me);
    await callTool(app, ToolName.GetProfile, {}, { Authorization: 'Bearer eyJ0eXAi.raw.token' });
    expect(microsoft.calls.every((c) => c.url.host === 'graph.microsoft.com')).toBe(true);
    expect(microsoft.calls[0]?.headers.get('Authorization')).toBe('Bearer eyJ0eXAi.raw.token');
  });

  it('reports a revoked sign-in as a tool error the model can relay', async () => {
    const { app } = setup(undefined, () =>
      Response.json({ error: 'invalid_grant', error_description: 'AADSTS50173: revoked' }, { status: 400 }),
    );
    const { body } = await callTool(app, ToolName.GetProfile);
    expect(body.result?.isError).toBe(true);
    expect(body.result?.content?.[0]?.text).toMatch(/Sign in again/);
  });
});

describe('/mcp tools', () => {
  it('lists every tool, with annotations that say what it changes', async () => {
    const { app } = setup();
    const { body } = await rpc(app, 'tools/list');
    const tools = body.result?.tools ?? [];
    expect(tools.map((t) => t.name).sort()).toEqual(Object.values(ToolName).sort());
    const byName = Object.fromEntries(tools.map((t) => [t.name, t.annotations]));
    expect(byName[ToolName.ListMessages]).toMatchObject({ readOnlyHint: true, destructiveHint: false });
    expect(byName[ToolName.CreateDraft]).toMatchObject({ readOnlyHint: false, destructiveHint: false });
    expect(byName[ToolName.SendDraft]).toMatchObject({ readOnlyHint: false, destructiveHint: true });
    expect(byName[ToolName.DeleteMessage]).toMatchObject({ destructiveHint: true });
  });

  it('is stateless: repeated calls need no session', async () => {
    const { app } = setup();
    for (let i = 0; i < 2; i++) expect((await rpc(app, 'tools/list')).status).toBe(200);
  });

  it('rejects invalid arguments without calling Microsoft', async () => {
    const { app, microsoft } = setup();
    const { body } = await callTool(app, ToolName.GetMessage, { message_id: 42 });
    expect(body.result?.isError ?? body.error).toBeTruthy();
    expect(microsoft.calls).toHaveLength(0);
  });

  it('reports Graph errors as tool errors, and logs the code only', async () => {
    const { app, logs } = setup(() =>
      graphError(404, 'ErrorItemNotFound', 'The specified object was not found.'),
    );
    const { body } = await callTool(app, ToolName.GetMessage, { message_id: 'AAMkSecretId' });
    expect(body.result).toMatchObject({ isError: true });
    expect(body.result?.content?.[0]?.text).toBe('ErrorItemNotFound: The specified object was not found.');
    const line = logs
      .map((l) => JSON.parse(l) as Record<string, unknown>)
      .find((l) => l.tool === 'get_message' && l.ok === false);
    expect(line).toMatchObject({ ok: false, error: 'ErrorItemNotFound' });
    expect(logs.join('\n')).not.toContain('AAMkSecretId');
  });

  it('hides unexpected failures behind a generic message, and logs them', async () => {
    const { app, logs } = setup(() => ({ value: 'not a list' }));
    const { body } = await callTool(app, ToolName.ListMailFolders);
    expect(body.result).toMatchObject({ isError: true, content: [{ text: 'Internal error' }] });
    expect(logs.join('\n')).toContain('[tool] failed unexpectedly');
  });

  it('logs how large a result was and what kind of tool ran, never its content', async () => {
    const { app, logs } = setup(() => me);
    await toolJson(app, ToolName.GetProfile);
    const line = logs
      .map((l) => JSON.parse(l) as Record<string, unknown>)
      .find((l) => l.tool === 'get_profile' && l.ok === true);
    expect(line).toMatchObject({ ok: true, effect: 'read' });
    expect(typeof line?.chars).toBe('number');
    expect(logs.join('\n')).not.toMatch(/Ann Example|ann@example\.com/);
  });

  it('never logs a token', async () => {
    const { app, logs } = setup(() => me);
    const credential = await credentialFor();
    await callTool(app, ToolName.GetProfile, {}, { Authorization: `Bearer ${credential}` });
    const all = logs.join('\n');
    expect(all).not.toContain(credential);
    expect(all).not.toContain(MS_REFRESH);
    expect(all).not.toContain(MS_ACCESS);
  });

  it('tags every log line of a request with the client IP and a token fingerprint', async () => {
    const { app, logs } = setup(() => me);
    const credential = await credentialFor();
    await callTool(
      app,
      ToolName.GetProfile,
      {},
      { Authorization: `Bearer ${credential}`, 'CF-Connecting-IP': '203.0.113.9' },
    );
    const fingerprint = await tokenFingerprint(credential);
    const tagged = logs
      .map((l) => JSON.parse(l) as Record<string, unknown>)
      .filter((l) => 'tool' in l || 'path' in l);
    expect(tagged.length).toBeGreaterThan(1);
    expect(tagged.every((l) => l.ip === '203.0.113.9' && l.tokenId === fingerprint)).toBe(true);
  });

  it('trades the token it was given on every request: the credential never changes', async () => {
    const { app, microsoft } = setup(
      () => me,
      () => tokenReply('rotated'),
    );
    await callTool(app, ToolName.GetProfile);
    await callTool(app, ToolName.GetProfile);
    const refreshes = microsoft.calls.filter((c) => c.url.host === 'login.microsoftonline.com');
    expect(refreshes.map((c) => (c.body as Record<string, string>).refresh_token)).toEqual([
      MS_REFRESH,
      MS_REFRESH,
    ]);
  });
});

describe('HTTP basics', () => {
  it('answers unknown paths with a JSON 404, logged without the query string', async () => {
    const { app, logs } = setup();
    const res = await app.request('/nope?secret=1');
    expect(res.status).toBe(404);
    expect(await res.json()).toEqual({ error: 'Not found' });
    expect(logs.join('\n')).toContain('[http] GET /nope 404');
    expect(logs.join('\n')).not.toContain('secret');
  });

  it('refuses oversized bodies', async () => {
    const { app, logs } = setup();
    const res = await app.request('/api/signin/redirect/finish', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ handle: 'x'.repeat(20_000) }),
    });
    expect(res.status).toBe(413);
    expect(logs.join('\n')).toContain('request rejected: too large');
  });
});

describe('/mcp other methods', () => {
  it('authenticates GET too, without reading a body', async () => {
    const { app } = setup();
    const res = await app.request('/mcp', {
      headers: { Authorization: `Bearer ${await credentialFor()}`, Accept: 'text/event-stream' },
    });
    expect(res.status).not.toBe(401);
  });

  it('tolerates a POST body that is not JSON', async () => {
    const { app } = setup();
    const res = await app.request('/mcp', {
      method: 'POST',
      headers: { ...MCP_HEADERS, Authorization: `Bearer ${await credentialFor()}` },
      body: 'not json',
    });
    expect(res.status).toBe(400);
  });
});
