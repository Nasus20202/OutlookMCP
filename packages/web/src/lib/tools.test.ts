import type { ToolInfo } from '@outlook-mcp/shared';
import { describe, expect, it } from 'vitest';

import { codeSegments, effectLabel, summary, toolArguments } from './tools';

const tool = (inputSchema: ToolInfo['inputSchema']): ToolInfo => ({
  name: 't',
  description: 'd',
  readOnly: true,
  destructive: false,
  inputSchema,
});

describe('toolArguments', () => {
  it('flattens properties and marks required ones', () => {
    const args = toolArguments(
      tool({
        properties: { message_id: { type: 'string', description: 'id' }, q: {} },
        required: ['message_id'],
      }),
    );
    expect(args).toEqual([
      { name: 'message_id', type: 'string', description: 'id', required: true },
      { name: 'q', type: 'any', description: undefined, required: false },
    ]);
  });

  it('reports defaults as text', () => {
    const [arg] = toolArguments(tool({ properties: { raw: { type: 'boolean', default: false } } }));
    expect(arg).toMatchObject({ name: 'raw', required: false, default: 'false' });
  });

  it('reports string defaults as they are', () => {
    const [arg] = toolArguments(tool({ properties: { folder: { type: 'string', default: 'inbox' } } }));
    expect(arg?.default).toBe('inbox');
  });

  it('handles tools without arguments', () => {
    expect(toolArguments(tool({}))).toEqual([]);
  });
});

describe('summary', () => {
  it.each([
    ['Show the site. Rarely needed.', 'Show the site'],
    [
      'Read one message by its `id` and get its body (`body`). Use this when',
      'Read one message by its id and get its body (body)',
    ],
    ['Open https://x.org/a.b now. Then go.', 'Open https://x.org/a.b now'],
    ['no punctuation', 'no punctuation'],
  ])('%s', (input, expected) => {
    expect(summary(input)).toBe(expected);
  });
});

describe('codeSegments', () => {
  it('marks backtick spans as code', () => {
    expect(codeSegments('call `message_id`/`event_id`.')).toEqual([
      { text: 'call ', code: false },
      { text: 'message_id', code: true },
      { text: '/', code: false },
      { text: 'event_id', code: true },
      { text: '.', code: false },
    ]);
  });

  it('leaves an unmatched backtick as text', () => {
    expect(codeSegments('a ` b')).toEqual([{ text: 'a ` b', code: false }]);
  });
});

describe('effectLabel', () => {
  it('names what a tool may do', () => {
    expect(effectLabel({ readOnly: true, destructive: false })).toEqual({ text: 'read-only', style: '' });
    expect(effectLabel({ readOnly: false, destructive: false })).toEqual({
      text: 'writes',
      style: 'badge-write',
    });
    expect(effectLabel({ readOnly: false, destructive: true })).toEqual({
      text: 'sends or deletes',
      style: 'badge-danger',
    });
  });
});
