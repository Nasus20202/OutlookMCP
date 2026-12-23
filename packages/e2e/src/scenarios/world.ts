import type { RunningWorker } from '@mcp-commons/e2e';
import { afterAll, beforeAll, beforeEach, inject } from 'vitest';

import { SCENARIO_GRAPH, SCENARIO_LOGIN } from '../microsoft/docker.ts';
import { ContainerNetwork } from '../microsoft/forward.ts';
import { sendToContainer } from '../microsoft/http.ts';
import { startWorker } from '../worker.ts';

export interface Scenario {
  worker: RunningWorker;
  network: ContainerNetwork;
  /** Signs in as a user and returns an access token the Worker accepts. */
  tokenFor(email: 'alice@contoso.com' | 'bob@contoso.com'): Promise<string>;
}

/** Starts the real Worker in front of the shared mock Graph container for the enclosing `describe`. */
export function useScenario(env: Record<string, string> = {}): Scenario {
  const { port } = inject('graph');
  const network = new ContainerNetwork(port, [SCENARIO_GRAPH, SCENARIO_LOGIN]);
  const scenario = {
    network,
    async tokenFor(email) {
      const res = await sendToContainer(
        port,
        new URL(SCENARIO_LOGIN).host,
        '/common/oauth2/v2.0/scenario-token',
        {
          method: 'POST',
          headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
          body: new TextEncoder().encode(new URLSearchParams({ email }).toString()),
        },
      );
      const body = JSON.parse(res.body.toString()) as { access_token?: string };
      if (body.access_token) return body.access_token;
      throw new Error(`Mock Graph gave no token for ${email}: ${res.status}`);
    },
  } as Scenario;

  beforeAll(async () => {
    // Reset the mock Graph state so each scenario file starts fresh.
    await sendToContainer(port, new URL(SCENARIO_LOGIN).host, '/common/oauth2/v2.0/scenario-reset', {
      method: 'POST',
      headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
      body: new TextEncoder().encode(''),
    });
    scenario.worker = await startWorker({
      bundleDir: inject('bundleDir'),
      network,
      env: {
        MICROSOFT_OUTLOOK_AUTHORIZE_URL: `${SCENARIO_LOGIN}/common/oauth2/v2.0/authorize`,
        MICROSOFT_OUTLOOK_TOKEN_URL: `${SCENARIO_LOGIN}/common/oauth2/v2.0/token`,
        MICROSOFT_OUTLOOK_DEVICE_CODE_URL: `${SCENARIO_LOGIN}/common/oauth2/v2.0/devicecode`,
        ...env,
      },
    });
  });
  afterAll(async () => {
    await scenario.worker.stop();
  });
  beforeEach(() => {
    network.reset();
  });
  return scenario;
}
