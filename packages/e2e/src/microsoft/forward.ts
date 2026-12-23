import type { Outbound } from '@mcp-commons/e2e';

import { sendToContainer } from './http.ts';

/** One request the Worker sent to the container. */
export interface Forwarded {
  method: string;
  path: string;
  host: string;
  authorization: string | null;
}

/**
 * The Worker's outbound network when Microsoft is a container: requests for the login or Graph host go to the
 * container's loopback port with the right `Host` header. Any other host is recorded as `stray` and refused.
 */
export class ContainerNetwork implements Outbound {
  readonly requests: Forwarded[] = [];
  readonly stray: URL[] = [];
  readonly #port: number;
  readonly #hosts: Set<string>;

  constructor(port: number, hosts: string[]) {
    this.#port = port;
    this.#hosts = new Set(hosts.map((h) => new URL(h).host));
  }

  reset(): void {
    this.requests.length = 0;
    this.stray.length = 0;
  }

  readonly fetch = async (request: Request): Promise<Response> => {
    const url = new URL(request.url);
    if (!this.#hosts.has(url.host)) {
      this.stray.push(url);
      return new Response('Unknown host', { status: 502 });
    }
    const hasBody = request.method !== 'GET' && request.method !== 'HEAD';
    const body = hasBody ? new Uint8Array(await request.arrayBuffer()) : undefined;
    this.requests.push({
      method: request.method,
      path: url.pathname,
      host: url.host,
      authorization: request.headers.get('Authorization'),
    });
    const upstream = await sendToContainer(this.#port, url.host, `${url.pathname}${url.search}`, {
      method: request.method,
      headers: Object.fromEntries(request.headers),
      ...(body && { body }),
    });
    upstream.headers.delete('content-encoding');
    upstream.headers.delete('content-length');
    upstream.headers.delete('transfer-encoding');
    const noBody = upstream.status === 204 || upstream.status === 304;
    return new Response(noBody ? null : new Uint8Array(upstream.body), {
      status: upstream.status,
      headers: upstream.headers,
    });
  };
}
