import { describe, expect, it } from 'vitest';

import { jsonContent, limitResult, MAX_RESULT_CHARS } from './define.ts';
import { annotationsFor } from './register.ts';

describe('limitResult', () => {
  it('leaves a short result alone', () => {
    expect(limitResult('{"a":1}')).toBe('{"a":1}');
  });

  it('cuts a long one, saying how much there was, and stays within the limit once escaped', () => {
    const text = JSON.stringify({ body: '"\\'.repeat(60_000) });
    const out = limitResult(text);
    expect(out.length).toBeLessThanOrEqual(MAX_RESULT_CHARS);
    const parsed = JSON.parse(out) as { truncated: boolean; total_chars: number; partial: string };
    expect(parsed).toMatchObject({ truncated: true, total_chars: text.length });
    expect(text.startsWith(parsed.partial)).toBe(true);
  });
});

describe('jsonContent', () => {
  it('says ok for an empty result', () => {
    expect(jsonContent(undefined)).toEqual([{ type: 'text', text: '{"ok":true}' }]);
  });
});

describe('annotationsFor', () => {
  it('marks only reads as read-only and idempotent, and only destructive tools as destructive', () => {
    expect(annotationsFor('read')).toEqual({
      readOnlyHint: true,
      destructiveHint: false,
      idempotentHint: true,
      openWorldHint: false,
    });
    expect(annotationsFor('write')).toMatchObject({
      readOnlyHint: false,
      destructiveHint: false,
      idempotentHint: false,
    });
    expect(annotationsFor('destructive')).toMatchObject({ readOnlyHint: false, destructiveHint: true });
  });
});
