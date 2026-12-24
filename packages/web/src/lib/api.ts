import {
  fetchAuthorizeContext as sharedFetchAuthorizeContext,
  fetchTools as sharedFetchTools,
  request,
  submitConsent,
} from '@mcp-commons/web/lib/api.ts';
import type {
  AuthorizeContextResponse,
  ConfigResponse,
  DevicePollRequest,
  DevicePollResponse,
  DeviceStartResponse,
  Provider,
  ProviderRequest,
  RedirectFinishRequest,
  RedirectStartResponse,
  SignInResult,
  ToolInfo,
} from '@outlook-mcp/shared';

export { submitConsent };

const postJson = <T>(url: string, body?: unknown) =>
  request<T>(url, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    ...(body !== undefined && { body: JSON.stringify(body) }),
  });

/** The providers users can sign in with, and which one is picked by default. */
export const fetchConfig = () => request<ConfigResponse>('/api/config');

export const fetchTools = (): Promise<ToolInfo[]> => sharedFetchTools<ToolInfo>();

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
  sharedFetchAuthorizeContext<AuthorizeContextResponse>(query);
