import { defineConfig } from 'vitest/config';

export default defineConfig({
  test: {
    name: 'e2e',
    include: ['src/**/*.test.ts'],
    // The client matrix needs the coding-agent CLIs (`pnpm test:clients`).
    exclude: ['src/browser/**', 'src/clients/**', 'src/scenarios/**', '**/node_modules/**'],
    globalSetup: ['src/global-setup.ts'],
    // Each file boots a workerd instance.
    testTimeout: 30_000,
    hookTimeout: 60_000,
  },
});
