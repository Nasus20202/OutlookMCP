import { describe, expect, it } from 'vitest';

import { createApp } from './app.ts';
import { testConfig } from './test-utils.ts';

describe('createApp', () => {
  it('works without injected dependencies', async () => {
    const res = await createApp(testConfig()).request('/api/config');
    expect(await res.json()).toEqual({ clientName: 'Test App', redirectUri: 'http://localhost' });
  });
});
