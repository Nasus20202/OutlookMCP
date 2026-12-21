import { Provider } from '@outlook-mcp/shared';

import type { AppConfig, ProviderConfig } from './config.ts';

/** A request the fake Microsoft received. */
export interface RecordedCall {
  method: string;
  url: URL;
  headers: Headers;
  /** Form fields for the identity platform, parsed JSON for Graph, undefined without a body. */
  body: unknown;
}

/** Returns the JSON body to answer with (status 200), or a ready Response. */
export type Responder = (call: RecordedCall) => unknown;

export const LOGIN_HOST = 'login.microsoftonline.com';
export const GRAPH_HOST = 'graph.microsoft.com';

/** What the fake sign-in service hands out; tests assert these never leak. */
export const MS_ACCESS = 'ms-access-token-0123456789';
export const MS_REFRESH = 'ms-refresh-token-0123456789';

export const tokenReply = (refresh = MS_REFRESH, access = MS_ACCESS) => ({
  token_type: 'Bearer',
  access_token: access,
  refresh_token: refresh,
  expires_in: 3600,
});

/**
 * A stand-in for Microsoft: the identity platform answers token requests with fresh tokens, and Graph requests go
 * to `graph`. Every request is recorded.
 */
export function fakeMicrosoft(
  graph: Responder = () => ({}),
  login: Responder = () => tokenReply(),
): { fetch: typeof fetch; calls: RecordedCall[]; graphCalls: () => RecordedCall[] } {
  const calls: RecordedCall[] = [];
  const fetchImpl: typeof fetch = async (input, init) => {
    const request = new Request(input, init);
    const raw = await request.text();
    const isForm = request.headers.get('Content-Type')?.includes('x-www-form-urlencoded');
    const url = new URL(request.url);
    const call: RecordedCall = {
      method: request.method,
      url,
      headers: request.headers,
      body: isForm
        ? Object.fromEntries(new URLSearchParams(raw))
        : raw
          ? (JSON.parse(raw) as unknown)
          : undefined,
    };
    calls.push(call);
    const out: unknown = await (url.host === LOGIN_HOST ? login(call) : graph(call));
    if (out instanceof Response) return out;
    return out === undefined ? new Response(null, { status: 204 }) : Response.json(out);
  };
  return { fetch: fetchImpl, calls, graphCalls: () => calls.filter((c) => c.url.host === GRAPH_HOST) };
}

/** A Graph error reply, shaped like Graph's. */
export const graphError = (status: number, code: string, message: string) =>
  Response.json({ error: { code, message } }, { status });

/** The client the tests sign in with: Microsoft's real endpoints (the fake answers them), another client id. */
export const TEST_CLIENT: ProviderConfig = {
  id: Provider.Outlook,
  label: 'Test Outlook',
  clientName: 'Test App',
  note: 'For tests.',
  clientId: 'test-client',
  authorizeUrl: 'https://login.microsoftonline.com/common/oauth2/v2.0/authorize',
  tokenUrl: 'https://login.microsoftonline.com/common/oauth2/v2.0/token',
  deviceCodeUrl: 'https://login.microsoftonline.com/common/oauth2/v2.0/devicecode',
  redirectUri: 'http://localhost',
  scopes: ['offline_access', 'https://graph.microsoft.com/Mail.ReadWrite'],
};

/** A second provider, so tests can see which client a request went to. */
export const TEST_THUNDERBIRD: ProviderConfig = {
  ...TEST_CLIENT,
  id: Provider.Thunderbird,
  label: 'Test Thunderbird',
  clientName: 'Other App',
  clientId: 'other-client',
  redirectUri: 'http://localhost:53682',
};

export const TEST_SECRET = 'a-secret-that-is-at-least-32-characters-long';

export const testConfig = (overrides: Partial<AppConfig> = {}): AppConfig => ({
  tokenSecret: TEST_SECRET,
  providers: [TEST_CLIENT, TEST_THUNDERBIRD],
  defaultProvider: Provider.Outlook,
  logLevel: 'error',
  ...overrides,
});
