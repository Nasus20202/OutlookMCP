import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { workerSetup } from '@mcp-commons/e2e';

const REPO_ROOT = resolve(dirname(fileURLToPath(import.meta.url)), '../../..');

export default workerSetup(REPO_ROOT);
