import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { browserSetup } from '@mcp-commons/e2e';

const REPO_ROOT = resolve(dirname(fileURLToPath(import.meta.url)), '../../../..');

export default browserSetup(REPO_ROOT);
