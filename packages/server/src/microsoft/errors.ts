/** Microsoft's sign-in service refused a request. The message is safe to show to the user. */
export class IdentityError extends Error {
  override name = 'IdentityError';

  /** The OAuth error code, such as `invalid_grant`. */
  readonly code: string;
  /** Entra's own error number (`AADSTS70000`), when it gave one: says exactly what went wrong. */
  readonly aadsts: string | undefined;

  constructor(code: string, message: string, aadsts?: string) {
    super(message);
    this.code = code;
    this.aadsts = aadsts;
  }
}

/** Microsoft Graph answered with an error. Its message is about the request, safe to show. */
export class GraphError extends Error {
  override name = 'GraphError';

  readonly status: number;
  readonly code: string;

  constructor(status: number, code: string, message: string) {
    super(`${code}: ${message}`);
    this.status = status;
    this.code = code;
  }
}

/** Anything that stopped us from getting a usable answer from Microsoft (network, HTTP status, bad body). */
export class TransportError extends Error {
  override name = 'TransportError';
}
