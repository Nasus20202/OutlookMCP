import { clientInfo as sharedClientInfo } from '@mcp-commons/worker';

import { tokenFrom } from './auth.ts';

/** Makes `ip`, `tokenId` and `userAgent` available to later middleware and routes as `c.get('client')`. */
export const clientInfo = () => sharedClientInfo(tokenFrom);
