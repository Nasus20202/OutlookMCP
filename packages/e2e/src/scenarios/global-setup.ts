import type { TestProject } from 'vitest/node';

import { bundleWorker } from '../build.ts';
import { removeLeftovers, startGraph } from '../microsoft/docker.ts';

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
  project.provide('bundleDir', bundleWorker());
  const graph = await startGraph();
  project.provide('graph', { port: graph.port });
  return () => graph.stop();
}
