import { errorHandler as sharedErrorHandler, type ErrorKinds, type Logger } from '@mcp-commons/worker';
import { RedirectError } from '@outlook-mcp/shared';

import { GraphError, IdentityError, TransportError } from '../microsoft/errors.ts';

export { HttpError, jsonError } from '@mcp-commons/worker';

/** How the shared error handler recognises Microsoft's errors, so it answers with the right status. */
const kinds: ErrorKinds = {
  isApiError: (error) => error instanceof GraphError,
  isTransportError: (error) => error instanceof TransportError,
  isNotAllowedError: () => false,
  isBadRequestError: (error): error is Error =>
    error instanceof RedirectError || error instanceof IdentityError,
};

/** Turns thrown errors into JSON error responses; unexpected ones are logged and reported opaquely. */
export const errorHandler = (logger: Logger) => sharedErrorHandler(logger, kinds);
