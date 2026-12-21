import { describe, expect, it } from 'vitest';

import { parseSignInRedirect, RedirectError } from './redirect.ts';

const REDIRECT = 'http://localhost';

describe('parseSignInRedirect', () => {
  it('reads the code and state from the query', () => {
    expect(parseSignInRedirect(' http://localhost/?code=abc&state=xyz&session_state=1 ', REDIRECT)).toEqual({
      code: 'abc',
      state: 'xyz',
    });
  });

  it('reads them from a fragment too', () => {
    expect(parseSignInRedirect('http://localhost/#code=abc&state=xyz', REDIRECT)).toEqual({
      code: 'abc',
      state: 'xyz',
    });
  });

  it('reports what Microsoft said when the sign-in failed', () => {
    expect(() =>
      parseSignInRedirect(
        'http://localhost/?error=access_denied&error_description=The+user+said+no%0AMore',
        REDIRECT,
      ),
    ).toThrow('Microsoft refused the sign-in: The user said no');
    expect(() => parseSignInRedirect('http://localhost/?error=access_denied', REDIRECT)).toThrow(
      /access_denied/,
    );
  });

  it.each([
    ['not a url'],
    ['http://localhost/'],
    ['http://localhost/?code=abc'],
    ['http://localhost/?state=x'],
  ])('rejects %j', (input) => {
    expect(() => parseSignInRedirect(input, REDIRECT)).toThrow(RedirectError);
  });
});
