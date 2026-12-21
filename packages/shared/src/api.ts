// Request and response bodies of the HTTP API used by the web UI.

import type { Provider } from './providers.ts';

/** One sign-in provider, as the setup page offers it. */
export interface ProviderOption {
  id: Provider;
  /** Short name the page shows. */
  label: string;
  /** The app name Microsoft's consent screen shows for it. */
  clientName: string;
  /** When to pick it. */
  note: string;
  /** Where Microsoft sends the browser after a browser sign-in: the address the user pastes back. */
  redirectUri: string;
}

export interface ConfigResponse {
  /** The providers the user can sign in with, in the order to offer them. */
  providers: ProviderOption[];
  /** The provider picked when the user has not chosen one. */
  defaultProvider: Provider;
}

export interface SchemaProperty {
  type?: string;
  description?: string;
  default?: unknown;
}

/** The subset of JSON Schema the UI renders. */
export interface InputSchema {
  properties?: Record<string, SchemaProperty>;
  required?: string[];
}

/** What a tool may do, as MCP annotations say it. */
export interface ToolHints {
  readOnly: boolean;
  destructive: boolean;
}

export interface ToolInfo extends ToolHints {
  name: string;
  description: string;
  inputSchema: InputSchema;
}

export interface ToolsResponse {
  tools: ToolInfo[];
}

export interface ErrorResponse {
  error: string;
}

/** The signed-in account, to show the user whose mailbox is connected. */
export interface Account {
  name: string;
  email: string;
}

/** A sign-in finished: the token an agent sends, and whose it is. */
export interface SignInResult {
  token: string;
  account: Account;
}

/** The provider a sign-in request is for. */
export interface ProviderRequest {
  provider: Provider;
}

/** A device-code sign-in started: what the user types where, and an opaque handle to poll with. */
export interface DeviceStartResponse {
  userCode: string;
  verificationUri: string;
  /** Seconds until the code expires. */
  expiresIn: number;
  /** Seconds to wait between polls. */
  interval: number;
  handle: string;
}

export interface DevicePollRequest {
  handle: string;
}

export type DevicePollResponse = { status: 'pending' } | ({ status: 'done' } & SignInResult);

/** A sign-in through the browser started: where to send the user, and an opaque handle to finish it with. */
export interface RedirectStartResponse {
  authorizeUrl: string;
  handle: string;
}

export interface RedirectFinishRequest {
  handle: string;
  /** The whole address Microsoft sent the browser to. */
  url: string;
}

/** What the OAuth consent screen shows for an authorization request. */
export interface AuthorizeContextResponse {
  /** Host the user will be sent back to; shown so they can see who is asking. */
  redirectHost: string;
}

/** The answer to an accepted consent form: where to send the user, carrying the authorization code. */
export interface AuthorizeSubmitResponse {
  redirectUrl: string;
}
