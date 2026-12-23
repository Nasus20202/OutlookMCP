import { browserFixtures } from '@mcp-commons/e2e';

import { MockMicrosoft } from '../mock/microsoft.ts';
import { MicrosoftVars, TOKEN_SECRET } from '../worker.ts';

export const test = browserFixtures({
  name: 'outlook-mcp',
  network: () => new MockMicrosoft(),
  env: { TOKEN_SECRET, ...MicrosoftVars },
});

export { expect } from '@mcp-commons/e2e';
