/**
 * A standalone mock of Microsoft identity platform and Graph API, for the scenario tests.
 * Runs as a plain Node.js HTTP server inside a Docker container, via tsx.
 */
import { createServer } from 'node:http';
import { handleLogin } from './login.ts';
import { handleGraph } from './graph.ts';
import { LOGIN_HOST, GRAPH_HOST, resetState } from './state.ts';
import { seed } from './seed.ts';

const PORT = Number(process.env.PORT ?? 8080);

// Initialise state on startup.
resetState(seed);

const server = createServer(async (req, res) => {
  const url = new URL(req.url ?? '/', `http://${req.headers.host ?? 'localhost'}`);
  const chunks: Buffer[] = [];
  for await (const chunk of req) chunks.push(chunk as Buffer);
  const raw = Buffer.concat(chunks).toString();
  const isForm = req.headers['content-type']?.includes('x-www-form-urlencoded');
  const body: unknown = isForm
    ? Object.fromEntries(new URLSearchParams(raw))
    : raw
      ? JSON.parse(raw)
      : undefined;

  const host = req.headers.host ?? '';
  const path = decodeURIComponent(url.pathname.replace(/^\/v1\.0/, ''));

  let response: Response;
  if (host.startsWith(LOGIN_HOST) || url.pathname.includes('oauth2')) {
    response = await handleLogin(url, body as Record<string, string>);
  } else if (host.startsWith(GRAPH_HOST) || url.pathname.startsWith('/v1.0')) {
    response = await handleGraph(
      { method: req.method ?? 'GET', headers: new Headers(req.headers as Record<string, string>) },
      url,
      path,
      body,
    );
  } else {
    response = new Response('Unknown host', { status: 502 });
  }

  res.writeHead(response.status, Object.fromEntries(response.headers));
  const text = await response.text();
  res.end(text);
});

server.listen(PORT, '0.0.0.0', () => {
  console.log(`Mock Microsoft Graph listening on port ${PORT}`);
});
