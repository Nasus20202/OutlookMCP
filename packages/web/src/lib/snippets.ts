import type { SnippetConfig } from '@mcp-commons/web/lib/snippets.ts';

import { SERVER_KEY } from './constants';

/** What the setup page tells an agent to do, and the header that carries the Outlook token. */
export const snippetConfig: SnippetConfig = {
  name: SERVER_KEY,
  authHeader: 'Authorization',
  credentialEnvVar: 'OUTLOOK_MCP_TOKEN',
  purpose:
    'Outlook MCP server so you can read my Outlook mail and calendar and draft emails and meetings for me',
  checkTool: 'get_profile',
  credentialWord: 'token',
  apiWord: 'Outlook',
  signInCredential: 'Microsoft sign-in',
  extraRule: 'Never send an email or invite anyone without asking me first.',
};
