import {
  agentPrompt,
  claudeCodeCommand,
  codexCommand,
  codexConfig,
  connectionHeaders,
  headerExamples,
  jsonConfig,
  oauthExamples,
  opencodeConfig,
} from '@mcp-commons/web/lib/snippets.ts';
import { beforeEach, describe, expect, it, vi } from 'vitest';

import { snippetConfig } from './snippets';

beforeEach(() => vi.stubGlobal('location', { origin: 'https://mcp.example' }));

describe('snippets', () => {
  it('sends the token as a bearer header', () => {
    expect(connectionHeaders(snippetConfig, { credential: 't' })).toEqual({ Authorization: 'Bearer t' });
  });

  it('renders a generic JSON config', () => {
    expect(JSON.parse(jsonConfig(snippetConfig, { credential: 't' }))).toEqual({
      mcpServers: {
        outlook: { type: 'http', url: 'https://mcp.example/mcp', headers: { Authorization: 'Bearer t' } },
      },
    });
  });

  it('renders a Claude Code command with the header', () => {
    expect(claudeCodeCommand(snippetConfig, { credential: 't' })).toBe(
      'claude mcp add --transport http outlook https://mcp.example/mcp \\\n  --header "Authorization: Bearer t"',
    );
  });

  it('renders OAuth examples without any credentials', () => {
    expect(JSON.parse(jsonConfig(snippetConfig, {}))).toEqual({
      mcpServers: { outlook: { type: 'http', url: 'https://mcp.example/mcp' } },
    });
    expect(claudeCodeCommand(snippetConfig, {})).toBe(
      'claude mcp add --transport http outlook https://mcp.example/mcp',
    );
  });

  it('renders OpenCode and Codex configs with the header', () => {
    expect(JSON.parse(opencodeConfig(snippetConfig, { credential: 't' }))).toMatchObject({
      mcp: {
        outlook: { type: 'remote', url: 'https://mcp.example/mcp', headers: { Authorization: 'Bearer t' } },
      },
    });
    expect(codexConfig(snippetConfig, { credential: 't' })).toBe(
      '[mcp_servers.outlook]\nurl = "https://mcp.example/mcp"\nhttp_headers = { "Authorization" = "Bearer t" }',
    );
  });

  it('lists the same agents for headers and OAuth, and OAuth examples carry no credentials', () => {
    const titles = (list: { title: string }[]) => list.map((e) => e.title);
    expect(titles(oauthExamples(snippetConfig))).toEqual(
      titles(headerExamples(snippetConfig, { credential: 't' })),
    );
    expect(oauthExamples(snippetConfig).every((e) => !/Bearer|token/i.test(e.code))).toBe(true);
  });

  it('reads the Codex token from an environment variable', () => {
    const cmd = codexCommand(snippetConfig, { credential: 't' });
    expect(cmd).toContain('export OUTLOOK_MCP_TOKEN=t');
    expect(cmd).toContain(
      'codex mcp add outlook --url https://mcp.example/mcp --bearer-token-env-var OUTLOOK_MCP_TOKEN',
    );
  });
});

describe('agentPrompt', () => {
  it('points the agent at llms.txt and at the endpoint', () => {
    const prompt = agentPrompt(snippetConfig);
    expect(prompt).toContain('https://mcp.example/llms.txt');
    expect(prompt).toContain('https://mcp.example/mcp');
  });

  it('keeps the token out of the chat and asks before sending', () => {
    const prompt = agentPrompt(snippetConfig);
    expect(prompt).not.toMatch(/Bearer [^<]/);
    expect(prompt).toMatch(/temporary file/);
    expect(prompt).toMatch(/\$\(cat PATH\)/);
    expect(prompt).toMatch(/Never send an email/);
  });
});
