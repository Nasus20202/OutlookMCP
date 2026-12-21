// A standalone mock of Microsoft identity platform and Graph API, for the scenario tests.
// Runs as a plain Node.js HTTP server inside a Docker container.
import { createServer } from 'node:http';
import { handleLogin } from './login.mjs';
import { handleGraph } from './graph.mjs';
import { LOGIN_HOST, GRAPH_HOST, resetState } from './state.mjs';
import { seed } from './seed.mjs';

const PORT = Number(process.env.PORT ?? 8080);

// Initialise state on startup.
resetState(seed);

const server = createServer(async (req, res) => {
  const url = new URL(req.url, `http://${req.headers.host}`);
  const chunks = [];
  for await (const chunk of req) chunks.push(chunk);
  const raw = Buffer.concat(chunks).toString();
  const isForm = req.headers['content-type']?.includes('x-www-form-urlencoded');
  const body = isForm ? Object.fromEntries(new URLSearchParams(raw)) : raw ? JSON.parse(raw) : undefined;

  const host = req.headers.host;
  const path = decodeURIComponent(url.pathname.replace(/^\/v1\.0/, ''));

  let response;
  if (host?.startsWith(LOGIN_HOST) || url.pathname.includes('oauth2')) {
    response = await handleLogin(url, body);
  } else if (host?.startsWith(GRAPH_HOST) || url.pathname.startsWith('/v1.0')) {
    response = await handleGraph(
      { method: req.method, headers: new Headers(req.headers) },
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
