import { describe, expect, it } from 'vitest';

import { createApp } from './app.ts';
import { testConfig } from './test-utils.ts';

describe('createApp', () => {
  it('works without injected dependencies', async () => {
    const res = await createApp(testConfig()).request('/api/config');
    expect(await res.json()).toEqual({
      providers: [
        {
          id: 'outlook',
          label: 'Test Outlook',
          clientName: 'Test App',
          note: 'For tests.',
          redirectUri: 'http://localhost',
        },
        {
          id: 'thunderbird',
          label: 'Test Thunderbird',
          clientName: 'Other App',
          note: 'For tests.',
          redirectUri: 'http://localhost:53682',
        },
      ],
      defaultProvider: 'outlook',
    });
  });
});
