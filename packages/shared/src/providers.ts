/** The public Microsoft OAuth clients a user can sign in with. */
export const Provider = {
  /** Microsoft's Office client: preauthorized for mail, calendar and contacts write. */
  Outlook: 'outlook',
  /** Mozilla Thunderbird's client: full Graph scopes, but many work tenants need admin approval for it. */
  Thunderbird: 'thunderbird',
} as const;
export type Provider = (typeof Provider)[keyof typeof Provider];

/** What the setup page shows for each provider, besides the client settings from the server's config. */
export interface ProviderInfo {
  id: Provider;
  /** Short name the page shows. */
  label: string;
  /** The app name Microsoft's consent screen shows for it. */
  clientName: string;
  /** When to pick it, in a sentence for the user. */
  note: string;
}

/** The providers, in the order the setup page offers them. */
export const PROVIDERS: readonly ProviderInfo[] = [
  {
    id: Provider.Outlook,
    label: 'Outlook',
    clientName: 'Microsoft Office',
    note: 'Uses Microsoft’s Office app registration. Works with most work and school accounts, including ones that need admin approval for other apps.',
  },
  {
    id: Provider.Thunderbird,
    label: 'Thunderbird',
    clientName: 'Mozilla Thunderbird',
    note: 'Uses Mozilla Thunderbird’s app registration. Full access, and works with personal accounts; some organisations block it.',
  },
];
