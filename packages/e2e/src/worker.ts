import { type Outbound, type RunningWorker, startWorker as start } from '@mcp-commons/e2e';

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

export interface WorkerOptions {
  /** Directory holding the bundled Worker, from the `bundleDir` provided by the global setup. */
  bundleDir: string;
  network: Outbound;
  /** Environment bindings, as in wrangler.jsonc; merged over the defaults. */
  env?: Record<string, string>;
}

/** Runs the bundled Outlook Worker in workerd with the test Microsoft vars and token secret. */
export function startWorker(options: WorkerOptions): Promise<RunningWorker> {
  return start({
    bundleDir: options.bundleDir,
    name: 'outlook-mcp',
    network: options.network,
    defaults: { TOKEN_SECRET, ...MicrosoftVars },
    ...(options.env && { env: options.env }),
  });
}
