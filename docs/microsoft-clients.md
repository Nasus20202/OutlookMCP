# Public Microsoft OAuth clients

Reference list of public (no-secret) Microsoft OAuth clients that can sign in to Microsoft Graph, gathered while
choosing the sign-in providers in `wrangler.jsonc`. Keep it here so a client id, redirect URI or scope set can be
switched to without redoing the research. The two in use are marked **in use**.

Endpoints for every v2.0 client:

- authorize: `https://login.microsoftonline.com/common/oauth2/v2.0/authorize`
- token: `https://login.microsoftonline.com/common/oauth2/v2.0/token`
- device code: `https://login.microsoftonline.com/common/oauth2/v2.0/devicecode`

## In use

| Provider        | Client id                              | Redirect URI                                                   | Notes                                                                                                                                                                                                                                         |
| --------------- | -------------------------------------- | -------------------------------------------------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| **outlook**     | `d3590ed6-52b3-4102-aeff-aad2292ab01c` | `https://login.microsoftonline.com/common/oauth2/nativeclient` | "Microsoft Office". Preauthorized for Mail.ReadWrite, Mail.Send, Calendars.ReadWrite, Contacts.ReadWrite, User.Read. Allowed on tenants that require admin approval for third-party apps. Works for personal accounts too. Device code works. |
| **thunderbird** | `9e5f94bc-e8a4-4e73-b8be-63364c29d753` | `http://localhost`                                             | "Mozilla Thunderbird". Full Graph scopes, personal accounts work. Refused on tenants that require admin approval for third-party apps (e.g. university tenants). Device code works.                                                           |

Scopes each uses:

- **outlook**: `offline_access`, `User.ReadBasic.All`, `Mail.ReadWrite`, `Mail.Send`, `Calendars.ReadWrite`,
  `Contacts.ReadWrite` (all preauthorized for it).
- **thunderbird**: `offline_access`, `User.Read`, `Mail.ReadWrite`, `Mail.Send`, `Calendars.ReadWrite`,
  `Contacts.Read`, `MailboxSettings.Read` (a third-party app, so it gets normal user consent instead of
  preauthorization).

`MICROSOFT_OUTLOOK_*` and `MICROSOFT_THUNDERBIRD_*` in `wrangler.jsonc` hold these; `MICROSOFT_DEFAULT_PROVIDER`
picks the one the setup page starts on.

## Other clients checked (not in use)

| Name                               | Client id                              | Redirect URI(s)                                                                                               | Preauthorized Graph scopes / result                                                                                                                                  |
| ---------------------------------- | -------------------------------------- | ------------------------------------------------------------------------------------------------------------- | -------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Outlook Mobile                     | `27922004-5251-4030-b22d-91ecd9a37ea4` | `msauth://com.microsoft.office.outlook/fcg80qvoM1YMKJZibjBwQcDfOno%3D` (from the APK: package + signing hash) | Read-only (`Mail.Read`, `User.Read`). Requesting Mail.ReadWrite/Mail.Send/Calendars.ReadWrite fails with AADSTS65002 (not preauthorized). Work/school accounts only. |
| Microsoft Teams                    | `1fec8e78-bce4-4aaf-ab1b-5451cc387264` | `https://login.microsoftonline.com/common/oauth2/nativeclient`                                                | Mail.ReadWrite, Mail.Send, Calendars.ReadWrite, MailboxSettings.ReadWrite, User.ReadBasic.All; no Contacts.Read.                                                     |
| Microsoft Azure CLI                | `04b07795-8ddb-461a-bbee-02f9e1bf7b46` | `http://localhost`, `https://login.microsoftonline.com/common/oauth2/nativeclient`                            | Not preauthorized for mail scopes.                                                                                                                                   |
| Microsoft Graph Command Line Tools | `14d82eec-204b-4c2f-b7e8-296a70dab67e` | `http://localhost`, `https://login.microsoftonline.com/common/oauth2/nativeclient`                            | Refused on tenants that require admin approval for third-party apps (AADSTS65001).                                                                                   |
| Microsoft Power Query for Excel    | `a672d62c-fc7b-4e81-a576-e60dc46e951d` | `https://login.microsoftonline.com/common/oauth2/nativeclient`                                                | Mail.ReadWrite, Mail.Send, Calendars.ReadWrite, Contacts.Read; no User.Read.                                                                                         |
| Microsoft Azure PowerShell         | `1950a258-227b-4e31-a9cf-717495945fc2` | `https://login.microsoftonline.com/common/oauth2/nativeclient`                                                | Not preauthorized for mail scopes.                                                                                                                                   |
| OneDrive SyncEngine                | `ab9b8c07-8f02-4f72-87fa-80105867a763` | `https://login.microsoftonline.com/common/oauth2/nativeclient`                                                | Files only.                                                                                                                                                          |
| Microsoft Authenticator            | `4813382a-8fa7-425e-ab75-3b753aab3abb` | —                                                                                                             | UserAuthenticationMethod only.                                                                                                                                       |
| Outlook Lite                       | `e9b154d0-7658-433b-bb25-6b8e0a8a7c59` | `msauth://com.microsoft.outlooklite/fcg80qvoM1YMKJZibjBwQcDfOno%3D`                                           | `User.Read` only.                                                                                                                                                    |
| Microsoft 365 web                  | `4765445b-32c6-49b0-83e6-1d93765276ca` | —                                                                                                             | Web app; not usable from a loopback redirect.                                                                                                                        |
| Microsoft 365 desktop              | `0ec893e0-5785-4de6-99da-4ed124e5296c` | —                                                                                                             | —                                                                                                                                                                    |
| Microsoft 365 mobile               | `d3590ed6-52b3-4102-aeff-aad2292ab01c` | same as Microsoft Office                                                                                      | Same client id as Office.                                                                                                                                            |
| Outlook web                        | `bc59ab01-8403-45c6-8796-ac3ef710b3e3` | —                                                                                                             | —                                                                                                                                                                    |

## How the facts were checked

- Preauthorized scopes: the `GraphPreConsent` CSV (first-party apps and the Graph permissions they may request
  without admin consent) and `secureworks/family-of-client-ids-research` scope map.
- Redirect URIs: the `consumers` authorize endpoint validates `redirect_uri` before sign-in; a client that accepts
  the URI redirects to `login.live.com`/the login page, one that does not answers "redirect_uri is not valid".
  For Outlook Mobile the URI was read from the APK manifest (`android:scheme=outlook-oauth`, package
  `com.microsoft.office.outlook`) and its signing certificate (SHA-1 `7dc83cd2abe833560c2896626e307041c0df3a7a`):
  `msauth://com.microsoft.office.outlook/<base64(sha1)>`.
- Tenant behaviour: tested against `login.microsoftonline.com/<tenant>/oauth2/v2.0/devicecode` and `/authorize`
  with `prompt=none` (a client the tenant allows answers `login_required`; a blocked one answers AADSTS65001/65002).
