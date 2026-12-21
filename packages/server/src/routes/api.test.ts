import type { ConfigResponse, ToolsResponse } from '@outlook-mcp/shared';
import { describe, expect, it } from 'vitest';

import { setup } from '../app-test-utils.ts';
import { testConfig } from '../test-utils.ts';
import { ToolName } from '../tools/names.ts';

describe('/api', () => {
  it('GET /api/config names the tenant', async () => {
    const { app } = setup(undefined, undefined, testConfig({ tenant: 'organizations' }));
    const res = await app.request('/api/config');
    expect(res.headers.get('Cache-Control')).toBe('public, max-age=300');
    expect(await res.json<ConfigResponse>()).toEqual({ tenant: 'organizations' });
  });

  it('GET /api/tools returns the catalog without needing a token', async () => {
    const { app } = setup();
    const res = await app.request('/api/tools');
    const { tools } = await res.json<ToolsResponse>();
    expect(res.status).toBe(200);
    expect(tools.map((t) => t.name)).toEqual(expect.arrayContaining(Object.values(ToolName)));
    expect(tools).toHaveLength(Object.values(ToolName).length);
    const getMessage = tools.find((t) => t.name === ToolName.GetMessage);
    expect(getMessage).toMatchObject({ readOnly: true, destructive: false });
    expect(getMessage?.inputSchema.required).toEqual(['message_id']);
    expect(tools.find((t) => t.name === ToolName.SendMessage)).toMatchObject({
      readOnly: false,
      destructive: true,
    });
    expect(tools.find((t) => t.name === ToolName.CreateDraft)).toMatchObject({
      readOnly: false,
      destructive: false,
    });
  });

  it('serves the same catalog object on later calls', async () => {
    const { app } = setup();
    const first = await (await app.request('/api/tools')).text();
    expect(await (await app.request('/api/tools')).text()).toBe(first);
  });
});
