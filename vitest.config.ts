import { defineConfig } from 'vitest/config';

export default defineConfig({
  test: {
    projects: ['packages/*'],
    coverage: {
      provider: 'v8',
      // The Worker's and the setup page's logic. Svelte components are covered by the browser tests, and the e2e
      // package is test code.
      include: ['packages/{server,shared}/src/**/*.ts', 'packages/web/src/lib/**/*.ts'],
      exclude: [
        '**/*.test.ts',
        '**/*test-utils.ts',
        '**/types/**',
        '**/server/src/worker.ts',
        '**/web/src/lib/router.svelte.ts',
      ],
      reporter: ['text-summary', 'text'],
      thresholds: { lines: 100, functions: 100, branches: 100, statements: 100 },
    },
  },
});
