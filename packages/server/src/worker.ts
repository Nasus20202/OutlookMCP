import { createApp } from './app.ts';
import { loadConfig } from './config.ts';
import { createLogger } from './logger.ts';

type App = ReturnType<typeof createApp>;

// Bindings are fixed for the lifetime of an isolate, so the app is built once, on the first request.
let app: App | undefined;

export default {
  fetch(request, env, ctx) {
    if (!app) {
      const config = loadConfig(env);
      app = createApp(config, { logger: createLogger(config.logLevel) });
    }
    return app.fetch(request, env, ctx);
  },
} satisfies ExportedHandler<Env>;
