import { describe, expect, it } from 'vitest';

import { decodeEntities, htmlToText } from './html-text.ts';
import { compact, odataString, page, parseRecipient, person, recipientList, tidyText } from './shape.ts';

describe('person', () => {
  it.each([
    [{ emailAddress: { name: 'Bob', address: 'bob@x.com' } }, 'Bob <bob@x.com>'],
    [{ emailAddress: { name: 'BOB@x.com', address: 'bob@x.com' } }, 'bob@x.com'],
    [{ emailAddress: { name: 'Room', address: null } }, 'Room'],
    [{ emailAddress: null }, undefined],
    [undefined, undefined],
  ])('%j → %s', (input, expected) => {
    expect(person(input)).toBe(expected);
  });
});

describe('parseRecipient', () => {
  it.each([
    ['bob@x.com', { emailAddress: { address: 'bob@x.com' } }],
    [' Bob <bob@x.com> ', { emailAddress: { address: 'bob@x.com', name: 'Bob' } }],
    ['"Doe, J." <j@x.com>', { emailAddress: { address: 'j@x.com', name: 'Doe, J.' } }],
    ['<j@x.com>', { emailAddress: { address: 'j@x.com' } }],
    ['Bob', undefined],
    ['Bob <not an address>', undefined],
  ])('%s', (input, expected) => {
    expect(parseRecipient(input)).toEqual(expected);
  });
});

describe('recipientList', () => {
  it('reads checked recipients and skips anything else', () => {
    expect(recipientList(['a@x.com', 'nope'])).toEqual([{ emailAddress: { address: 'a@x.com' } }]);
  });
});

describe('helpers', () => {
  it('compacts empty values but keeps false and zero', () => {
    expect(compact({ a: undefined, b: null, c: '', d: [], e: false, f: 0, g: 'x' })).toEqual({
      e: false,
      f: 0,
      g: 'x',
    });
  });

  it('tidies text', () => {
    expect(tidyText('a  \r\n\r\n\r\n\rb\u00a0\n')).toBe('a\n\nb');
  });

  it('pages text', () => {
    expect(page('abcdef', 2, 3)).toEqual({ text: 'cde', total_chars: 6, next_offset: 5 });
    expect(page('abcdef', 4, 3)).toEqual({ text: 'ef', total_chars: 6, next_offset: null });
  });

  it('escapes OData strings', () => {
    expect(odataString("o'neil")).toBe("'o''neil'");
  });
});

describe('htmlToText', () => {
  it('keeps the words, line breaks, lists and link targets', () => {
    expect(
      htmlToText(
        '<html><head><style>p{}</style></head><body><!-- c --><p>Hello&nbsp;<b>there</b></p><ul><li>one</li><li>two</li></ul>' +
          '<a href="https://a.example">https://a.example</a><br/><a href=\'https://b.example\'>B</a><script>x()</script></body></html>',
      ),
    ).toBe('Hello there\n\n- one\n- two\nhttps://a.example\nB (https://b.example)');
  });

  it('decodes entities, leaving unknown and invalid ones alone', () => {
    expect(decodeEntities('&lt;a&gt; &#39;&#x27; &QUOT; &bogus; &#0; &#x110000;')).toBe(
      "<a> '' \" &bogus; &#0; &#x110000;",
    );
  });
});
