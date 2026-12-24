import { Sealer as SharedSealer } from '@mcp-commons/worker';

/** Every sealed value carries this prefix, so a raw Microsoft token is never mistaken for one of ours. */
const PREFIX = 'om1.';

/**
 * Seals client ids, codes and tokens with the shared AES-GCM sealer, under Outlook's own prefix.
 * Kept as a subclass so call sites and tests keep the `new Sealer(secret)` shape while remaining a `SharedSealer`.
 */
export class Sealer extends SharedSealer {
  constructor(secret: string, now: () => number = Date.now) {
    super({ prefix: PREFIX, secret, now });
  }

  /** True for strings that look like ours, so raw Microsoft tokens are never mistaken for them. */
  static isSealed(value: string): boolean {
    return value.startsWith(PREFIX);
  }
}
