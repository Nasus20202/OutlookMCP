import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';

import { expectMatchesFile } from '@mcp-commons/e2e';

/** Where the expected responses live: `expected/<area>/<name>.json`, or `.md` for a tool that answers in text. */
const EXPECTED = join(dirname(fileURLToPath(import.meta.url)), 'expected');

/** Everything in a response that changes from one run to the next, replaced by a stable stand-in. */
function normalise(value: unknown, key = ''): unknown {
  if (Array.isArray(value)) return value.map((item) => normalise(item, key));
  if (typeof value === 'object' && value !== null) {
    return Object.fromEntries(Object.entries(value).map(([k, v]) => [k, normalise(v, k)]));
  }
  // Ids the mock generates per-run.
  if (typeof value === 'string' && /^AAMk-(draft|ev)-\d+$/.test(value)) return '<id>';
  return value;
}

/** Compares a tool's answer with the file in `expected/`. */
export function expectedResponse(name: string, actual: unknown): void {
  expectMatchesFile(EXPECTED, name, actual, normalise);
}
