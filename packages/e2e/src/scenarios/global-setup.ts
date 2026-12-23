import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { bundleWorker } from '@mcp-commons/e2e';
import type { TestProject } from 'vitest/node';

import { removeLeftovers, startGraph } from '../microsoft/docker.ts';

const REPO_ROOT = resolve(dirname(fileURLToPath(import.meta.url)), '../../../..');

declare module 'vitest' {
  export interface ProvidedContext {
    /** Directory with the bundled Worker (`worker.js`). */
    bundleDir: string;
    /** The mock Graph container every scenario file shares. */
    graph: { port: number };
  }
}

export default async function setup(project: TestProject): Promise<() => Promise<void>> {
  await removeLeftovers();
  project.provide('bundleDir', bundleWorker({ repoRoot: REPO_ROOT }));
  const graph = await startGraph();
  project.provide('graph', { port: graph.port });
  return () => graph.stop();
}
