import { defineConfig } from 'vitest/config';

// Scenarios against a mock Microsoft Graph in Docker; Docker must be running, so this is not part of `pnpm test`.
export default defineConfig({
  test: {
    name: 'e2e-scenarios',
    include: ['src/scenarios/**/*.scenario.test.ts'],
    globalSetup: ['src/scenarios/global-setup.ts'],
    // One mock Graph serves every file: files must not overlap.
    fileParallelism: false,
    testTimeout: 30_000,
    // Pulling the image the first time takes a while.
    hookTimeout: 120_000,
  },
});
