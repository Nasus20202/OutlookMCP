import { llmsTxtUrl, mcpEndpoint, SERVER_KEY } from './constants';

/** Headers an agent must send with every request. */
export function connectionHeaders(token: string): Record<string, string> {
  return { Authorization: `Bearer ${token}` };
}

/** Generic remote-MCP config accepted by most agents and IDEs (shape varies slightly by client). */
export function jsonConfig(token: string): string {
  return JSON.stringify(
    { mcpServers: { [SERVER_KEY]: { type: 'http', url: mcpEndpoint(), headers: connectionHeaders(token) } } },
    null,
    2,
  );
}

/** Remote-MCP config for OAuth sign-in: no credentials in it, the client runs the OAuth flow itself. */
export function oauthJsonConfig(): string {
  return JSON.stringify({ mcpServers: { [SERVER_KEY]: { type: 'http', url: mcpEndpoint() } } }, null, 2);
}

/**
 * A prompt the user pastes into their agent, which then sets the server up by following llms.txt.
 * It never holds the token: the user signs in through OAuth, or keeps the token in a file.
 */
export function agentPrompt(): string {
  return [
    'Set up the Outlook MCP server so you can read my Outlook mail and calendar and draft emails and meetings for me.',
    '',
    `1. Read the setup guide at ${llmsTxtUrl()} and follow it.`,
    `2. Add the MCP server ${mcpEndpoint()} to your MCP settings as "${SERVER_KEY}" (remote, Streamable HTTP).`,
    '3. Sign me in. If your client supports OAuth, use it: I will sign in to Microsoft on the page it opens. Otherwise do not ask me to paste the token into the chat. Ask me to save the token from the setup page in a temporary file outside any git repository, and to tell you the file path. Never open or print that file yourself: pass it to commands with shell substitution, such as "$(cat PATH)", in the "Authorization: Bearer <token>" header, and delete the file when you are done.',
    '4. Check the connection by calling get_profile, then tell me it works and what you can do now.',
    '',
    'Never write my token into a file that is committed to git. Never send an email or invite anyone without asking me first.',
  ].join('\n');
}

/** Claude Code with OAuth: add the server, then sign in from its /mcp menu. */
export const oauthClaudeCodeCommand = (): string =>
  `claude mcp add --transport http ${SERVER_KEY} ${mcpEndpoint()}`;

/** Example for one specific agent, Claude Code. */
export function claudeCodeCommand(token: string): string {
  const headers = Object.entries(connectionHeaders(token)).map(([k, v]) => `  --header "${k}: ${v}"`);
  return [`claude mcp add --transport http ${SERVER_KEY} ${mcpEndpoint()}`, ...headers].join(' \\\n');
}

/** A copyable config for one agent. */
export interface ConfigExample {
  title: string;
  code: string;
  /** Extra step after saving the config, e.g. how to sign in. */
  note?: string | undefined;
}

const tomlString = (value: string) => JSON.stringify(value);

const OPENCODE_SCHEMA = 'https://opencode.ai/config.json';

/** Name of the environment variable the Codex command reads the token from. */
const TOKEN_ENV_VAR = 'OUTLOOK_MCP_TOKEN';

/** Codex's config.toml; static headers go in an inline table. */
export function codexConfig(token: string): string {
  const headers = Object.entries(connectionHeaders(token))
    .map(([k, v]) => `${tomlString(k)} = ${tomlString(v)}`)
    .join(', ');
  return `[mcp_servers.${SERVER_KEY}]\nurl = ${tomlString(mcpEndpoint())}\nhttp_headers = { ${headers} }`;
}

/** Codex command that reads the token from an environment variable. */
export const codexCommand = (token: string): string =>
  `export ${TOKEN_ENV_VAR}=${token}\ncodex mcp add ${SERVER_KEY} --url ${mcpEndpoint()} --bearer-token-env-var ${TOKEN_ENV_VAR}`;

/** OpenCode's opencode.json: a remote server with static headers. */
export function opencodeConfig(token: string): string {
  return JSON.stringify(
    {
      $schema: OPENCODE_SCHEMA,
      mcp: {
        [SERVER_KEY]: {
          type: 'remote',
          url: mcpEndpoint(),
          enabled: true,
          headers: connectionHeaders(token),
        },
      },
    },
    null,
    2,
  );
}

/** Examples for sending the token as a header: generic, then a file and a command per agent. */
export function headerExamples(token: string): ConfigExample[] {
  return [
    { title: 'Generic MCP config (JSON)', code: jsonConfig(token) },
    { title: 'Claude Code: file (.mcp.json)', code: jsonConfig(token) },
    { title: 'Claude Code: command', code: claudeCodeCommand(token) },
    { title: 'OpenCode: file (opencode.json)', code: opencodeConfig(token) },
    {
      title: 'OpenCode: command',
      code: 'opencode mcp add',
      note: 'Interactive, and it cannot set headers: choose “Remote”, enter the URL, then add the header in the file above.',
    },
    { title: 'Codex: file (~/.codex/config.toml)', code: codexConfig(token) },
    { title: 'Codex: command', code: codexCommand(token) },
  ];
}

/** Examples for OAuth sign-in: no credentials, the client runs the flow itself. */
export function oauthExamples(): ConfigExample[] {
  const url = mcpEndpoint();
  return [
    { title: 'Generic MCP config (JSON)', code: oauthJsonConfig() },
    { title: 'Claude Code: file (.mcp.json)', code: oauthJsonConfig() },
    {
      title: 'Claude Code: command',
      code: oauthClaudeCodeCommand(),
      note: 'Then run /mcp in Claude Code and choose “Authenticate”.',
    },
    {
      title: 'OpenCode: file (opencode.json)',
      code: JSON.stringify(
        { $schema: OPENCODE_SCHEMA, mcp: { [SERVER_KEY]: { type: 'remote', url } } },
        null,
        2,
      ),
    },
    {
      title: 'OpenCode: command',
      code: `opencode mcp auth ${SERVER_KEY}`,
      note: 'Run it after saving the file.',
    },
    {
      title: 'Codex: file (~/.codex/config.toml)',
      code: `[mcp_servers.${SERVER_KEY}]\nurl = ${tomlString(url)}`,
    },
    {
      title: 'Codex: command',
      code: `codex mcp add ${SERVER_KEY} --url ${url}`,
      note: `Codex detects OAuth and opens the sign-in. Later, run codex mcp login ${SERVER_KEY} to sign in again.`,
    },
  ];
}
