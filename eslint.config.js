import { mcpEslintConfig } from '@mcp-commons/config/eslint';

export default mcpEslintConfig({
  tsconfigRootDir: import.meta.dirname,
  // Mock server sources run in Docker via tsx, outside the project's tsconfig.
  ignores: ['packages/e2e/src/microsoft/server/'],
});
