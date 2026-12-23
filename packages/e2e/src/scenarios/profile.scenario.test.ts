import { McpClient } from '@mcp-commons/e2e';
import { beforeAll, describe, it } from 'vitest';

import { expectedResponse } from './golden.ts';
import { json } from './helpers.ts';
import { useScenario } from './world.ts';

// What a model learns first: who it is and what mail folders exist.
describe('profile and mail folders', () => {
  const s = useScenario();
  let alice: McpClient;

  beforeAll(async () => {
    alice = McpClient.bearer(s.worker, await s.tokenFor('alice@contoso.com'));
  });

  it('get_profile describes the signed-in user', async () => {
    expectedResponse('profile/get_profile', await json(alice, 'get_profile'));
  });

  it('list_mail_folders lists inbox, drafts and sent items with counts', async () => {
    expectedResponse('profile/list_mail_folders', await json(alice, 'list_mail_folders'));
  });
});
