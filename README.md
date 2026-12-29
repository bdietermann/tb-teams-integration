# TB Teams Integration

Adds a **Create Teams meeting** button to the Thunderbird event dialog (or the event tab, if events are set to open in a tab). When clicked, the add-on authenticates the user with Microsoft (OAuth 2.0 + PKCE), creates an online meeting via Microsoft Graph, and injects the join link into the event description (and location if empty).
This addon requires an app registration in Microsoft Entra to get the needed Application ID; this ID can be used on multiple instances. Personal Microsoft accounts can only use calendar scheduling (the app registration in Entra needs to allow consumer sign-in).

## Setup (Microsoft Entra ID)

1. Create a new App Registration in Microsoft Entra ID.
2. Note the **Application (client) ID**.
3. Add a redirect URI that matches the add-on's redirect URI shown in the Options page. Select "Single-page application" (SPA) as platform.
   - The options page shows a value like `https://<extension-id>.extensions.mozilla.org/`.
4. Enable the following **Microsoft Graph** delegated permissions:
   - `OnlineMeetings.ReadWrite`
   - `Calendars.ReadWrite`
   - `openid`, `profile`, `offline_access`
5. Grant admin consent for the tenant (recommended for corporate environments).

> Note: In **Direct meeting** mode, Graph online meetings created with `/me/onlineMeetings` are not automatically stored as Exchange calendar events. This add-on inserts the join URL into the local Thunderbird event instead.

## Thunderbird Setup

1. Open Thunderbird.
2. Go to **Tools -> Add-ons and Themes -> Extensions**.
3. Download the latest XPI from the GitHub Releases page.
4. Click the gear icon and choose **Install Add-on From File...**.
5. Select the downloaded `.xpi` file to install.
6. Open **Add-on Options** and fill in:
   - Application ID
   - Tenant (use your tenant GUID, domain or organizations; default `organizations`)
   - Authority host (default `https://login.microsoftonline.com`)
7. Use **Test connection** to verify sign-in.
8. Create a new calendar event and click the **Teams** button in the toolbar.

## Notes

- This add-on uses delegated OAuth; each user must sign in the first time they click the button.
- If the user is already signed in to Microsoft in the auth window, SSO will reduce friction.
- Tokens are stored in Thunderbird extension storage and refreshed automatically.
- Direct meetings use `/me/onlineMeetings` and require a work or school account with Teams/Exchange licensing.
- Calendar scheduling uses `/me/events` with `isOnlineMeeting` and works for personal accounts only if the app allows consumer sign-in.
- App registration (Application ID) is required for all account types.

## Meeting Modes

- **Direct meeting**: Creates a Teams meeting via `/me/onlineMeetings` and inserts the join link into the Thunderbird event.
- **Calendar schedule**: Creates a calendar event via `/me/events` with `isOnlineMeeting=true`. The join link may not be returned for some personal accounts.

## Enterprise Deployment

You can build a preconfigured add-on for your organization without changing any source file. Put your values in an `org-config.json` file (it is git-ignored). Start from `org-config.template.json`: it has an example value and an explanation for every key and build:

```sh
./scripts/build-xpi.sh                       # uses ./org-config.json if it exists
./scripts/build-xpi.sh --config my-org.json  # or an explicit file (also: $TB_TEAMS_CONFIG)
./scripts/build-xpi.sh --no-config           # generic build
```

All keys are optional:

| Key | Effect |
| --- | --- |
| `applicationId` | Default Entra Application (client) ID. Users are then not asked to enter one. |
| `tenant` | Default tenant (GUID, domain, `organizations`, `common`, `consumers`). |
| `authorityHost` | Default authority host. |
| `accountMode` | `work` or `personal`. |
| `meetingMode` | `direct` or `calendar`. |
| `orgName`, `optionsNotice` | Shows a notice card at the top of the options page. |
| `addonId` | Overrides the add-on ID in `manifest.json`. The OAuth redirect URI is derived from it, so keep it stable once registered in Entra. |
| `name` | Overrides the add-on name. |
| `versionSuffix` | Appended as a 4th version part (`0.3.1` + `2` = `0.3.1.2`). |
| `strictMaxVersion` | Overrides `strict_max_version`. |
| `updateUrl` | Overrides `update_url` (https), the address of `updates.json` for automatic updates. |
| `xpiName` | Output file name (without `.xpi`). |

The build copies the sources to `dist/stage`, writes the runtime values to `shared/org-config.js` and patches `manifest.json` there, then zips the staged copy. Keys starting with `_` are treated as comments; unknown keys fail the build. `node scripts/test.js --config org-config.json` checks a config file.

### Automatic updates

Thunderbird checks the manifest's `browser_specific_settings.gecko.update_url` about once a day and installs a newer version from there (over HTTPS; no ATN signing needed). The build writes `dist/updates.json` next to the XPI: it names the built version, links to the XPI **in the same folder** as `updates.json` and includes its SHA-256 hash. Upload both files side by side.

- The generic build points to the latest GitHub release, which contains both files.
- `updateUrl` in the org config, or `--update-url <url>` on the command line, replaces the address.
- Thunderbird only installs a higher version. `--version-suffix <n>` replaces `versionSuffix` for one build.
- The add-on ID and the update URL must stay the same in every version. Installations without an update URL have to be updated by hand once.

### Release checklist

1. Bump `version` in `manifest.json` (e.g. `0.3.1` → `0.3.2`).
2. Commit: `git commit -am "Release 0.3.2"`.
3. Tag with the same version: `git tag v0.3.2`.
4. Push branch and tag: `git push --follow-tags`.
5. The GitHub workflow creates a draft release with the XPI and `updates.json`. Publish it to make it the latest release; installed add-ons then update within about a day.


## Security and Data Handling

This add-on requests the minimum permissions needed for OAuth (`identity`) and local settings storage (`storage`). It shows an “unrestricted access” warning because it uses a Thunderbird Experiment API to add the Teams button to the event dialog; experiments are treated as privileged even if the declared permissions are minimal.

What it can access:
- Calendar event data visible in the event dialog (title, start/end time, location, description) to create the meeting and insert the join URL.

What is stored locally:
- OAuth access and refresh tokens and their expiration time in Thunderbird’s extension storage.

Where data is sent:
- Microsoft login endpoints for OAuth.
- Microsoft Graph (`/me/onlineMeetings` and `/me/events`) to create the meeting.

The add-on does not transmit data to any other servers.

## Development

Key files:
- `manifest.json`
- `background.js`
- `experiments/teamsDialog/parent.js`
- `experiments/teamsDialog/schema.json`
- `options/options.html`
- `options/options.js`
- `options/options.css`
- `shared/org-config.js` (organization defaults, `null` in the generic build)
- `shared/constants.js`
- `shared/validation.js`
- `scripts/build-xpi.sh` / `scripts/build.js`
- `scripts/test.js`

Build:
- `scripts/build-xpi.sh` (outputs `dist/tb-teams-integration.xpi`, or `dist/<xpiName>.xpi` with an org config)

Tests:
- `node scripts/test.js`
