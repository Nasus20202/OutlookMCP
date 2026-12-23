import type { RunningWorker } from '@mcp-commons/e2e';
import { afterAll, beforeAll, beforeEach, inject } from 'vitest';

import { MockMicrosoft } from './mock/microsoft.ts';
import { startWorker } from './worker.ts';

export interface World {
  worker: RunningWorker;
  microsoft: MockMicrosoft;
}

/**
 * Starts the real Worker with a mock Microsoft behind it for the tests of the enclosing `describe`, and resets
 * the mock between tests (and, with `clearLogs`, the Worker's captured log lines). The returned object is filled in
 * once the Worker is up.
 */
export function useWorld(env: Record<string, string> = {}, options: { clearLogs?: boolean } = {}): World {
  const microsoft = new MockMicrosoft();
  const world = { microsoft } as World;

  beforeAll(async () => {
    world.worker = await startWorker({ bundleDir: inject('bundleDir'), network: microsoft, env });
  });
  afterAll(async () => {
    await world.worker.stop();
  });
  beforeEach(async () => {
    microsoft.reset();
    if (options.clearLogs) await world.worker.clearLogs();
  });
  return world;
}
