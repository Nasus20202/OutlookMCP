import { test as base } from '@playwright/test';

import { type Stack, startStack } from './stack.ts';

interface WorkerFixtures {
  stack: Stack;
}

interface TestFixtures {
  /** Forgets what the previous test did to the mock Microsoft. */
  resetMock: undefined;
}

export const test = base.extend<TestFixtures, WorkerFixtures>({
  stack: [
    // Playwright reads the fixtures a function needs from its first parameter, so it must be a pattern.
    // eslint-disable-next-line no-empty-pattern
    async ({}, use) => {
      const bundleDir = process.env.E2E_BUNDLE_DIR;
      const webDir = process.env.E2E_WEB_DIR;
      if (!(bundleDir && webDir)) throw new Error('The Playwright global setup did not run');
      const stack = await startStack({ bundleDir, webDir });
      await use(stack);
      await stack.stop();
    },
    { scope: 'worker' },
  ],
  baseURL: async ({ stack }, use) => {
    await use(stack.url);
  },
  resetMock: [
    async ({ stack }, use) => {
      stack.microsoft.reset();
      await use(undefined);
    },
    { auto: true },
  ],
});

export { expect } from '@playwright/test';
