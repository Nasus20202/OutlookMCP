/** Alternative to `Authorization: Bearer <token>` for clients that cannot set that header. */
export const TOKEN_HEADER = 'X-Outlook-Token';

/** Thunderbird's public Microsoft client: a desktop app, so it may only redirect to a loopback address. */
export const THUNDERBIRD_CLIENT_ID = '9e5f94bc-e8a4-4e73-b8be-63364c29d753';

/** Where Microsoft sends the browser after a sign-in started with the pasted-address flow. Nothing listens there. */
export const LOOPBACK_REDIRECT = 'http://localhost';

/** Delegated Microsoft Graph permissions the server asks for. `offline_access` yields a refresh token. */
export const GRAPH_SCOPES = [
  'offline_access',
  'https://graph.microsoft.com/User.Read',
  'https://graph.microsoft.com/Mail.ReadWrite',
  'https://graph.microsoft.com/Mail.Send',
  'https://graph.microsoft.com/Calendars.ReadWrite',
  'https://graph.microsoft.com/Contacts.Read',
  'https://graph.microsoft.com/MailboxSettings.Read',
] as const;
