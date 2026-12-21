/** Raised for a pasted address that does not carry a usable sign-in result. Safe to show to users. */
export class RedirectError extends Error {
  override name = 'RedirectError';
}

/** What Microsoft put in the address it sent the browser to after a sign-in. */
export interface SignInRedirect {
  code: string;
  state: string;
}

/**
 * Reads the authorization code from the address Microsoft redirected to (`<redirectUri>?code=…&state=…`). For a
 * loopback or custom-scheme redirect the page fails to load, since nothing listens on the user's machine; the
 * address bar still has it.
 */
export function parseSignInRedirect(input: string, redirectUri: string): SignInRedirect {
  let url: URL;
  try {
    url = new URL(input.trim());
  } catch {
    throw new RedirectError(`Paste the whole address from the browser, starting with ${redirectUri}.`);
  }
  const params = new URLSearchParams(url.search || url.hash.replace(/^#/, ''));
  const error = params.get('error');
  if (error) {
    const description = params.get('error_description')?.split('\n')[0]?.trim() ?? '';
    throw new RedirectError(`Microsoft refused the sign-in: ${description === '' ? error : description}`);
  }
  const code = params.get('code');
  const state = params.get('state');
  if (!(code && state))
    throw new RedirectError('That address has no sign-in code. Sign in again and copy it.');
  return { code, state };
}
