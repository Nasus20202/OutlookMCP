import { describe, expect, it } from 'vitest';

import { createLogger } from '../logger.ts';
import {
  fakeMicrosoft,
  MS_ACCESS,
  MS_REFRESH,
  type Responder,
  TEST_CLIENT,
  tokenReply,
} from '../test-utils.ts';
import { IdentityError, TransportError } from './errors.ts';
import { MicrosoftIdentity } from './identity.ts';

function setup(login: Responder = () => tokenReply(), fetchImpl?: typeof fetch) {
  const microsoft = fakeMicrosoft(undefined, login);
  const logs: string[] = [];
  const identity = new MicrosoftIdentity({
    fetch: fetchImpl ?? microsoft.fetch,
    logger: createLogger('debug', (_l, line) => logs.push(line)),
    client: { ...TEST_CLIENT, clientId: 'client-1' },
  });
  return { identity, calls: microsoft.calls, logs };
}

const fields = (body: unknown) => body as Record<string, string>;
const aadError = (error: string, description: string, status = 400) =>
  Response.json({ error, error_description: description }, { status });

describe('MicrosoftIdentity', () => {
  it('keeps query parameters the configured authorize URL already has', () => {
    const identity = new MicrosoftIdentity({
      fetch,
      logger: createLogger('error'),
      client: { ...TEST_CLIENT, authorizeUrl: 'https://login.example.com/authorize?p=b2c' },
    });
    const url = new URL(identity.authorizeUrl('c', 's'));
    expect(url.host).toBe('login.example.com');
    expect(url.searchParams.get('p')).toBe('b2c');
    expect(url.searchParams.get('state')).toBe('s');
  });

  it('builds the authorize URL for the loopback redirect, with PKCE and every scope', () => {
    const url = new URL(setup().identity.authorizeUrl('challenge', 'state-1'));
    expect(`${url.origin}${url.pathname}`).toBe(
      'https://login.microsoftonline.com/common/oauth2/v2.0/authorize',
    );
    expect(Object.fromEntries(url.searchParams)).toMatchObject({
      client_id: 'client-1',
      response_type: 'code',
      redirect_uri: TEST_CLIENT.redirectUri,
      code_challenge: 'challenge',
      code_challenge_method: 'S256',
      state: 'state-1',
      scope: TEST_CLIENT.scopes.join(' '),
    });
  });

  it('starts a device-code sign-in', async () => {
    const { identity, calls } = setup(() => ({
      device_code: 'dc',
      user_code: 'ABC',
      verification_uri: 'https://microsoft.com/devicelogin',
      expires_in: '900',
    }));
    expect(await identity.startDeviceCode()).toEqual({
      deviceCode: 'dc',
      userCode: 'ABC',
      verificationUri: 'https://microsoft.com/devicelogin',
      expiresIn: 900,
      interval: 5,
    });
    expect(calls[0]?.url.pathname).toBe('/common/oauth2/v2.0/devicecode');
    expect(fields(calls[0]?.body)).toMatchObject({
      client_id: 'client-1',
      scope: TEST_CLIENT.scopes.join(' '),
    });
  });

  it('rejects a device-code answer it cannot read', async () => {
    await expect(setup(() => ({ user_code: 'x' })).identity.startDeviceCode()).rejects.toThrow(
      TransportError,
    );
  });

  it('reports a pending device code, and asks to slow down when told to', async () => {
    const pending = setup(() => aadError('authorization_pending', 'AADSTS70016: not yet'));
    expect(await pending.identity.pollDeviceCode('dc')).toEqual({ pending: true, slowDown: false });
    expect(pending.logs.join('\n')).not.toContain('failed');
    const slow = setup(() => aadError('slow_down', 'slow'));
    expect(await slow.identity.pollDeviceCode('dc')).toEqual({ pending: true, slowDown: true });
  });

  it('returns the tokens once the device code is done', async () => {
    const { identity, calls } = setup();
    expect(await identity.pollDeviceCode('dc')).toEqual({
      accessToken: MS_ACCESS,
      refreshToken: MS_REFRESH,
      expiresIn: 3600,
    });
    expect(fields(calls[0]?.body)).toMatchObject({
      grant_type: 'urn:ietf:params:oauth:grant-type:device_code',
      device_code: 'dc',
    });
  });

  it('turns an expired device code into a readable error', async () => {
    const { identity } = setup(() => aadError('expired_token', 'AADSTS70020: expired'));
    await expect(identity.pollDeviceCode('dc')).rejects.toThrow(
      'The code expired before the sign-in was finished',
    );
  });

  it('redeems a code with the verifier and the loopback redirect', async () => {
    const { identity, calls } = setup();
    await identity.redeemCode('the-code', 'the-verifier');
    expect(fields(calls[0]?.body)).toMatchObject({
      grant_type: 'authorization_code',
      code: 'the-code',
      code_verifier: 'the-verifier',
      redirect_uri: TEST_CLIENT.redirectUri,
    });
  });

  it('refreshes, and never logs a token', async () => {
    const { identity, calls, logs } = setup(() => tokenReply('new-refresh'));
    expect((await identity.refresh('old-refresh')).refreshToken).toBe('new-refresh');
    expect(fields(calls[0]?.body)).toMatchObject({
      grant_type: 'refresh_token',
      refresh_token: 'old-refresh',
    });
    expect(logs.join('\n')).not.toMatch(/old-refresh|new-refresh|ms-access/);
    expect(logs.join('\n')).toContain('microsoft token refresh ok');
  });

  it.each([
    [
      'invalid_grant',
      'AADSTS70008: The refresh token has expired',
      'The Microsoft sign-in has expired or was revoked',
    ],
    [
      'invalid_grant',
      'AADSTS65001: The user or administrator has not consented',
      'Your organisation has to approve',
    ],
    ['authorization_declined', 'AADSTS70000', 'The sign-in was declined.'],
    ['bad_verification_code', 'x', 'The sign-in code is not valid'],
    [
      'invalid_request',
      'AADSTS50059: No tenant.\r\nTrace ID: abc',
      'Microsoft refused the sign-in (invalid_request): AADSTS50059: No tenant.',
    ],
    ['server_error', '', 'Microsoft refused the sign-in (server_error)'],
  ])('explains %s (%s)', async (error, description, message) => {
    const { identity, logs } = setup(() => aadError(error, description));
    const failure = identity.refresh('r');
    await expect(failure).rejects.toThrow(IdentityError);
    await expect(failure).rejects.toThrow(message);
    expect(logs.join('\n')).not.toContain('Trace ID');
  });

  it('keeps the AADSTS code for the logs', async () => {
    const { identity, logs } = setup(() => aadError('invalid_grant', 'AADSTS70008: expired'));
    await expect(identity.refresh('r')).rejects.toMatchObject({
      code: 'invalid_grant',
      aadsts: 'AADSTS70008',
    });
    expect(logs.find((l) => l.includes('failed'))).toContain('"aadsts":"AADSTS70008"');
  });

  it('fails as a transport error when Microsoft is unreachable or answers nonsense', async () => {
    const down = setup(undefined, () => Promise.reject(new Error('offline')));
    await expect(down.identity.refresh('r')).rejects.toThrow('Could not reach Microsoft');
    await expect(setup(() => new Response('oops', { status: 503 })).identity.refresh('r')).rejects.toThrow(
      'Microsoft returned HTTP 503',
    );
    await expect(setup(() => ({ access_token: 'a' })).identity.refresh('r')).rejects.toThrow(
      'Microsoft sent no refresh token',
    );
    expect(down.logs.join('\n')).toContain('"error":"transport"');
  });

  it('calls fetch as a plain function, which Workers require', async () => {
    const receivers: unknown[] = [];
    const fetchImpl = function (this: unknown) {
      receivers.push(this);
      return Promise.resolve(Response.json(tokenReply()));
    } as unknown as typeof fetch;
    await setup(undefined, fetchImpl).identity.refresh('r');
    expect(receivers).toEqual([undefined]);
  });
});
