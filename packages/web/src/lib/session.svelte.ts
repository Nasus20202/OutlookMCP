import type { Provider, ProviderOption, SignInResult } from '@outlook-mcp/shared';

import { fetchConfig } from './api';
import type { Session } from './types/session';

export const session: Session = $state({
  token: '',
  account: undefined,
  config: undefined,
  provider: undefined,
});

/** Keeps a finished sign-in for the other steps of the page. */
export function signedIn(result: SignInResult): void {
  session.token = result.token;
  session.account = result.account;
}

/** Loads the providers and where each lands, once; picks the default if the user has not chosen. */
export async function loadConfig(): Promise<void> {
  session.config ??= await fetchConfig();
  session.provider ??= session.config.defaultProvider;
}

/** The provider option the user picked (or the default), once the config is loaded. */
export function chosenProvider(): ProviderOption | undefined {
  const { config, provider } = session;
  return config?.providers.find((p) => p.id === (provider ?? config.defaultProvider));
}

/** Picks a provider, forgetting a sign-in made with another one. */
export function chooseProvider(provider: Provider): void {
  if (session.provider === provider) return;
  session.provider = provider;
  session.token = '';
  session.account = undefined;
}
