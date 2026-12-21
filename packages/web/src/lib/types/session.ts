import type { Account, ConfigResponse, Provider } from '@outlook-mcp/shared';

// State shared by the page's steps.
export interface Session {
  /** The token for agents, sealed by the server; kept in memory only. */
  token: string;
  /** Whose mailbox the token opens. */
  account: Account | undefined;
  /** The server's sign-in settings; undefined until loaded. */
  config: ConfigResponse | undefined;
  /** The provider the user picked; undefined until they do. */
  provider: Provider | undefined;
}
