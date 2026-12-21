import { convertV4MiniflareOptions, Miniflare } from 'miniflare';

const COMPATIBILITY_DATE = '2026-10-12';

export const TOKEN_SECRET = 'e2e-token-secret-that-is-long-enough-0123456789';

const OUTLOOK_SCOPES =
  'offline_access https://graph.microsoft.com/User.ReadBasic.All https://graph.microsoft.com/Mail.ReadWrite ' +
  'https://graph.microsoft.com/Mail.Send https://graph.microsoft.com/Calendars.ReadWrite ' +
  'https://graph.microsoft.com/Contacts.ReadWrite';
const THUNDERBIRD_SCOPES =
  'offline_access https://graph.microsoft.com/User.Read https://graph.microsoft.com/Mail.ReadWrite ' +
  'https://graph.microsoft.com/Mail.Send https://graph.microsoft.com/Calendars.ReadWrite ' +
  'https://graph.microsoft.com/Contacts.Read https://graph.microsoft.com/MailboxSettings.Read';

/** The sign-in settings, as wrangler.jsonc has them (a test checks), with client ids of the tests' own. */
export const MicrosoftVars = {
  MICROSOFT_OUTLOOK_CLIENT_ID: 'e2e-outlook-client',
  MICROSOFT_OUTLOOK_AUTHORIZE_URL: 'https://login.microsoftonline.com/common/oauth2/v2.0/authorize',
  MICROSOFT_OUTLOOK_TOKEN_URL: 'https://login.microsoftonline.com/common/oauth2/v2.0/token',
  MICROSOFT_OUTLOOK_DEVICE_CODE_URL: 'https://login.microsoftonline.com/common/oauth2/v2.0/devicecode',
  MICROSOFT_OUTLOOK_REDIRECT_URI: 'https://login.microsoftonline.com/common/oauth2/nativeclient',
  MICROSOFT_OUTLOOK_SCOPES: OUTLOOK_SCOPES,
  MICROSOFT_THUNDERBIRD_CLIENT_ID: 'e2e-thunderbird-client',
  MICROSOFT_THUNDERBIRD_AUTHORIZE_URL: 'https://login.microsoftonline.com/common/oauth2/v2.0/authorize',
  MICROSOFT_THUNDERBIRD_TOKEN_URL: 'https://login.microsoftonline.com/common/oauth2/v2.0/token',
  MICROSOFT_THUNDERBIRD_DEVICE_CODE_URL: 'https://login.microsoftonline.com/common/oauth2/v2.0/devicecode',
  MICROSOFT_THUNDERBIRD_REDIRECT_URI: 'http://localhost',
  MICROSOFT_THUNDERBIRD_SCOPES: THUNDERBIRD_SCOPES,
  MICROSOFT_DEFAULT_PROVIDER: 'outlook',
};

export interface LogLine {
  level: string;
  msg: string;
  [field: string]: unknown;
}

/** Where the Worker's outbound requests go: the mock Microsoft. */
export interface Outbound {
  fetch(request: Request): Promise<Response>;
}

export interface WorkerOptions {
  /** Directory holding the bundled Worker, from the `bundleDir` provided by the global setup. */
  bundleDir: string;
  network: Outbound;
  /** Environment bindings, as in wrangler.jsonc; merged over the defaults. */
  env?: Record<string, string>;
}

export interface RunningWorker {
  /** `http://host:port` of the Worker, as callers see it. */
  origin: string;
  fetch(path: string, init?: RequestInit): Promise<Response>;
  /** Like `fetch`, for a request the Worker should see as sent to `publicOrigin`: a proxy in front of it. */
  fetchVia(publicOrigin: string, path: string, init?: RequestInit): Promise<Response>;
  /** Every JSON log line the Worker has written so far. */
  logs(): Promise<LogLine[]>;
  /** Forgets the log lines so far (after waiting for in-flight ones), so a test sees only its own. */
  clearLogs(): Promise<void>;
  /** The Worker's raw log output, for asserting that something never appears in it. */
  rawLogs(): Promise<string>;
  stop(): Promise<void>;
}

/**
 * Runs the bundled Worker in workerd (the Cloudflare runtime) with its outbound network replaced by
 * `network`: every request the Worker makes to Microsoft lands there.
 */
export async function startWorker(options: WorkerOptions): Promise<RunningWorker> {
  const raw: string[] = [];
  const miniflare = new Miniflare(
    convertV4MiniflareOptions({
      handleStructuredLogs: (log) => raw.push(log.message),
      workers: [
        {
          name: 'outlook-mcp',
          modules: true,
          scriptPath: `${options.bundleDir}/worker.js`,
          modulesRoot: options.bundleDir,
          compatibilityDate: COMPATIBILITY_DATE,
          compatibilityFlags: ['nodejs_compat'],
          bindings: { TOKEN_SECRET, ...MicrosoftVars, LOG_LEVEL: 'debug', ...options.env },
          outboundService: (request) => options.network.fetch(request),
        },
      ],
    }),
  );
  const origin = (await miniflare.ready).origin;

  // Miniflare ships its own copy of undici, whose types differ nominally from Node's; the values are compatible.
  const dispatch = (url: string, init: RequestInit): Promise<Response> =>
    // eslint-disable-next-line @typescript-eslint/no-unnecessary-type-assertion -- needed for tsc, which resolves the two undici copies separately
    miniflare.dispatchFetch(url, init as never) as unknown as Promise<Response>;

  // Log lines arrive over a separate channel from responses, so give them a moment to land.
  const settle = () => new Promise((resolve) => setTimeout(resolve, 100));
  return {
    origin,
    fetch: (path, init) => dispatch(`${origin}${path}`, { redirect: 'manual', ...init }),
    fetchVia: (publicOrigin, path, init) =>
      dispatch(`${publicOrigin}${path}`, { redirect: 'manual', ...init }),
    async logs() {
      await settle();
      return raw.flatMap((line) => {
        try {
          return [JSON.parse(line) as LogLine];
        } catch {
          return [];
        }
      });
    },
    async clearLogs() {
      await settle();
      raw.length = 0;
    },
    async rawLogs() {
      await settle();
      return raw.join('\n');
    },
    stop: () => miniflare.dispose(),
  };
}
