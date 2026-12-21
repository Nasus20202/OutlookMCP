import type {
  AuthorizeContextResponse,
  AuthorizeSubmitResponse,
  ConfigResponse,
  DevicePollRequest,
  DevicePollResponse,
  DeviceStartResponse,
  ErrorResponse,
  Provider,
  ProviderRequest,
  RedirectFinishRequest,
  RedirectStartResponse,
  SignInResult,
  ToolInfo,
  ToolsResponse,
} from '@outlook-mcp/shared';

async function readError(res: Response): Promise<string> {
  const body = (await res.json().catch(() => ({}))) as Partial<ErrorResponse>;
  return body.error ?? `Backend returned ${res.status}`;
}

/** Sends a request and returns its JSON body, or throws with the backend's message. */
async function request<T>(url: string, init?: RequestInit): Promise<T> {
  const res = await fetch(url, init);
  if (!res.ok) throw new Error(await readError(res));
  return (await res.json()) as T;
}

const postJson = <T>(url: string, body?: unknown) =>
  request<T>(url, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    ...(body !== undefined && { body: JSON.stringify(body) }),
  });

/** The providers users can sign in with, and which one is picked by default. */
export const fetchConfig = () => request<ConfigResponse>('/api/config');

export async function fetchTools(): Promise<ToolInfo[]> {
  return (await request<ToolsResponse>('/api/tools')).tools;
}

/** Starts a sign-in with a code the user types at Microsoft, with the chosen provider's client. */
export const startDeviceSignIn = (provider: Provider) =>
  postJson<DeviceStartResponse>('/api/signin/device', { provider } satisfies ProviderRequest);

export const pollDeviceSignIn = (handle: string) =>
  postJson<DevicePollResponse>('/api/signin/device/poll', { handle } satisfies DevicePollRequest);

/** Starts a sign-in in the browser, which ends on the provider's redirect address the user pastes back. */
export const startRedirectSignIn = (provider: Provider) =>
  postJson<RedirectStartResponse>('/api/signin/redirect', { provider } satisfies ProviderRequest);

export const finishRedirectSignIn = (handle: string, url: string) =>
  postJson<SignInResult>('/api/signin/redirect/finish', { handle, url } satisfies RedirectFinishRequest);

/** Who is asking for access, for an authorization request (the query string the client sent). */
export const fetchAuthorizeContext = (query: string) =>
  request<AuthorizeContextResponse>(`/oauth/request${query}`);

/** Submits the consent form; resolves to the address to send the user back to, carrying the code. */
export async function submitConsent(fields: Record<string, string>): Promise<string> {
  const submitted = await request<AuthorizeSubmitResponse>('/oauth/authorize', {
    method: 'POST',
    body: new URLSearchParams(fields),
  });
  return submitted.redirectUrl;
}
