/** OAuth login endpoints for the mock Microsoft identity platform. */
import { createHash, randomBytes } from 'node:crypto';
import {
  USERS,
  token,
  aadError,
  access,
  refresh,
  codes,
  devices,
  resetState,
} from './state.ts';
import { seed } from './seed.ts';
import type { MockUser } from './types.ts';

function tokens(user: MockUser): Response {
  const at = token('at');
  const rt = token('rt');
  access.set(at, user);
  refresh.set(rt, user);
  return Response.json({
    token_type: 'Bearer',
    access_token: at,
    refresh_token: rt,
    expires_in: 3600,
  });
}

export async function handleLogin(
  url: URL,
  form: Record<string, string>,
): Promise<Response> {
  // Test-only shortcut: reset all state between scenario files.
  if (url.pathname.endsWith('/scenario-reset')) {
    resetState(seed);
    return Response.json({ reset: true });
  }
  // Test-only shortcut: issue tokens directly for scenario tests.
  if (url.pathname.endsWith('/scenario-token')) {
    const email = form.email ?? 'alice@contoso.com';
    const user = USERS.find((u) => u.email === email) ?? USERS[0];
    if (!user) throw new Error('No users configured');
    return tokens(user);
  }
  if (url.pathname.endsWith('/devicecode')) {
    const userCode = randomBytes(4).toString('hex').toUpperCase();
    const deviceCode = `${token('dc')}:${userCode}`;
    devices.set(deviceCode, null);
    return Response.json({
      device_code: deviceCode,
      user_code: userCode,
      verification_uri: 'https://microsoft.com/devicelogin',
      expires_in: 900,
      interval: 1,
    });
  }
  if (!url.pathname.endsWith('/token')) return new Response('Not found', { status: 404 });
  switch (form.grant_type) {
    case 'refresh_token': {
      const user = refresh.get(form.refresh_token ?? '');
      if (!user) return aadError('invalid_grant', 'AADSTS70008: The refresh token has expired or is invalid.');
      return tokens(user);
    }
    case 'authorization_code': {
      const pending = codes.get(form.code ?? '');
      codes.delete(form.code ?? '');
      if (!pending) return aadError('invalid_grant', 'AADSTS70000: The code is invalid or was already used.');
      const challenge = createHash('sha256').update(form.code_verifier ?? '').digest('base64url');
      if (challenge !== pending.challenge || form.redirect_uri !== pending.redirect)
        return aadError('invalid_grant', 'AADSTS501481: The code verifier does not match.');
      if (form.client_id !== pending.clientId)
        return aadError('invalid_grant', 'AADSTS70000: The code was issued to another client.');
      return tokens(pending.user);
    }
    case 'urn:ietf:params:oauth:grant-type:device_code': {
      const device = form.device_code ?? '';
      if (!devices.has(device)) return aadError('expired_token', 'AADSTS70020: expired');
      const user = devices.get(device);
      if (!user) return aadError('authorization_pending', 'AADSTS70016: pending');
      devices.delete(device);
      return tokens(user);
    }
    default:
      return aadError('unsupported_grant_type', 'AADSTS70003');
  }
}
