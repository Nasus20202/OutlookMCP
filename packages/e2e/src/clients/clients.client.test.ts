import { mkdirSync, mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

import {
  type FakeModel,
  McpClient,
  run,
  type RunResult,
  type Stack,
  startFakeModel,
  startStack,
  type Step,
} from '@mcp-commons/e2e';
import { afterAll, beforeAll, describe, expect, inject, it } from 'vitest';

import { signIn as signInOnPage } from '../helpers.ts';
import { ALICE, MockMicrosoft } from '../mock/microsoft.ts';
import { MicrosoftVars, TOKEN_SECRET } from '../worker.ts';
import { type ClientDriver, DRIVERS, installed } from './drivers.ts';
import { approveAuthorization, authorizationUrl } from './oauth.ts';

/*
 * The verification matrix: each coding-agent CLI (rows) is pointed at the real Worker over HTTP, once with the
 * token in its MCP configuration and, where the CLI can sign in without a terminal, once through OAuth. A scripted
 * model (see fake-model.ts) makes the CLI call the tools below, so no model account or login is involved.
 * Each tool is a column: did the call reach Microsoft Graph, and did the result come back to the model?
 */

interface ToolCase extends Step {
  /** `METHOD path` of the Graph calls the Worker must make. */
  graph: string[];
  /** Text the model must get back. */
  returns: string;
}

const CASES: ToolCase[] = [
  { tool: 'get_profile', args: {}, graph: ['GET /me', 'GET /me/mailboxSettings'], returns: ALICE.email },
  { tool: 'list_mail_folders', args: {}, graph: ['GET /me/mailFolders'], returns: 'inbox' },
  {
    tool: 'list_messages',
    args: { search: 'lunch', folder_id: 'all' },
    graph: ['GET /me/messages'],
    returns: 'Lunch on Friday?',
  },
  {
    tool: 'get_message',
    args: { message_id: 'AAMk-msg-report' },
    graph: ['GET /me/messages/AAMk-msg-report', 'GET /me/messages/AAMk-msg-report/attachments'],
    returns: 'numbers for Q1',
  },
  {
    tool: 'read_attachment',
    args: { message_id: 'AAMk-msg-report', attachment_id: 'att-csv' },
    graph: ['GET /me/messages/AAMk-msg-report/attachments/att-csv/$value'],
    returns: 'month,revenue',
  },
  {
    tool: 'create_reply_draft',
    args: { message_id: 'AAMk-msg-report', comment: 'Thanks!' },
    graph: ['POST /me/messages/AAMk-msg-report/createReply'],
    returns: 'RE: Quarterly report',
  },
  {
    tool: 'list_events',
    args: { start: '2025-03-04', end: '2025-03-05' },
    graph: ['GET /me/calendarView'],
    returns: 'Standup',
  },
];

type Auth = 'token' | 'oauth';
const AUTH_LABEL: Record<Auth, string> = { token: 'token in the config', oauth: 'OAuth sign-in' };

/** `E2E_CLIENTS=codex,claude` runs only those rows (CI runs one per job, each with only its CLI installed). */
const SELECTED = process.env.E2E_CLIENTS?.split(',').map((name) => name.trim());

const MATRIX = DRIVERS.filter((driver) => !SELECTED || SELECTED.includes(driver.command)).flatMap((driver) =>
  (['token', 'oauth'] as const)
    .filter((auth) => auth === 'token' || driver.login)
    .map((auth) => ({ driver, auth, name: `${driver.name}, ${AUTH_LABEL[auth]}` })),
);

/** Set where the CLIs are meant to be installed (CI), so that a missing one fails instead of skipping. */
const REQUIRED = !!process.env.E2E_REQUIRE_CLIENTS;
const RUN_TIMEOUT_MS = 90_000;

const environment = (driver: ClientDriver, setup: Parameters<ClientDriver['env']>[0]) => ({
  PATH: process.env.PATH ?? '',
  ...driver.env(setup),
});

describe.each(MATRIX)('$name', ({ driver, auth }) => {
  const version = installed(driver.command);
  let stack: Stack<MockMicrosoft>;
  let model: FakeModel;
  let result: RunResult;
  let signIn: RunResult | undefined;
  let home: string;
  /** The Graph calls made during the run, and the access tokens they carried. */
  let graphCalls: string[];
  let graphTokens: (string | null)[];
  /** Access tokens Microsoft issued during the run: only these may reach Graph. */
  let credential: string | undefined;

  if (!version && REQUIRED) it('is installed', () => expect.fail(`${driver.command} is not on PATH`));

  describe.skipIf(!version)(`(${version})`, () => {
    beforeAll(
      async () => {
        home = mkdtempSync(join(tmpdir(), `mcp-client-${driver.command}-`));
        const cwd = join(home, 'work');
        mkdirSync(cwd);
        stack = await startStack({
          bundleDir: inject('bundleDir'),
          webDir: inject('webDir'),
          name: 'outlook-mcp',
          network: () => new MockMicrosoft(),
          env: { TOKEN_SECRET, ...MicrosoftVars },
          oauth: false,
        });
        model = await startFakeModel(driver.invoker, CASES);
        credential =
          auth === 'token' ? (await signInOnPage(stack.worker, stack.network, ALICE)).token : undefined;
        const setup = { modelUrl: model.url, mcpUrl: `${stack.url}/mcp`, credential, home };
        const env = environment(driver, setup);

        if (auth === 'oauth' && driver.login) {
          let approval: Promise<void> | undefined;
          signIn = await run(driver.login.command ?? driver.command, driver.login.args(setup), {
            env,
            cwd,
            timeoutMs: RUN_TIMEOUT_MS,
            openStdin: true,
            onOutput: (output) => {
              const url = authorizationUrl(output);
              if (url && !approval) approval = approveAuthorization(url, stack.network);
            },
          });
          await approval;
          await driver.login.cleanup?.(setup);
        }
        stack.network.requests.length = 0;

        result = await run(driver.command, driver.args(setup), { env, cwd, timeoutMs: RUN_TIMEOUT_MS });
        const graph = stack.network.requests.filter((r) => r.host === 'graph');
        graphCalls = graph.map((r) => `${r.method} ${r.path}`);
        graphTokens = graph.map((r) => r.authorization);
      },
      RUN_TIMEOUT_MS * 2 + 10_000,
    );

    afterAll(async () => {
      await model.stop();
      await stack.stop();
      if (!process.env.E2E_KEEP_HOME) rmSync(home, { recursive: true, force: true });
    });

    if (auth === 'oauth') {
      it('signs in through the consent flow', () => {
        const tail = `${signIn?.stdout.slice(-1500)}\n${signIn?.stderr.slice(-1500)}`;
        expect(signIn?.timedOut, tail).toBe(false);
        expect(signIn?.code, tail).toBe(0);
      });
    }

    it('runs the scripted session to the end', () => {
      const tail = `${result.stdout.slice(-1500)}\n${result.stderr.slice(-1500)}`;
      expect(result.timedOut, tail).toBe(false);
      expect(result.code, tail).toBe(0);
      expect(model.transcript.stuckOn, 'the client never offered this tool').toBeUndefined();
    });

    it.skipIf(!driver.listsAllTools)('is offered every tool the server has', async () => {
      const credential = (await signInOnPage(stack.worker, stack.network, ALICE)).token;
      const served = (await McpClient.bearer(stack.worker, credential).listTools()).map((tool) => tool.name);
      expect(served.length).toBeGreaterThan(CASES.length);
      expect([...model.transcript.offered].sort()).toEqual(served.sort());
    });

    it('acts as the signed-in user, with tokens Microsoft issued to them', () => {
      expect(graphCalls.length).toBeGreaterThan(0);
      for (const authorization of graphTokens) expect(stack.network.ownerOf(authorization)).toBe(ALICE);
    });

    describe.each(CASES)('$tool', (step) => {
      it('reaches Microsoft Graph through the Worker', () => {
        for (const call of step.graph) expect(graphCalls).toContain(call);
      });

      it('returns the result to the model', () => {
        const output = model.transcript.outputs[CASES.indexOf(step)];
        expect(output, 'the client never sent the tool result back').toBeDefined();
        expect(output?.text).toContain(step.returns);
      });
    });
  });
});
