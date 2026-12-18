# De Oever Handtekeningen

A centrally deployed Outlook add-in for Vzw De Oever. It creates personal signatures from the employee's own Microsoft 365 work profile and shared signatures from the mailbox shown by Outlook. The organisation manages one template, one set of rules and one add-in ID.

[Employee help and example](https://b1ts-admin.github.io/Outlook-Signature-De-Oever/) · [Lists and permissions](docs/SHAREPOINT.md) · [Administrator setup](docs/DEPLOYMENT.md) · [Configuration and behaviour](docs/DESIGN.md) · [Pilot checklist](docs/TESTING.md)

## Upgrade an existing deployment

**Web release 1.2.0 adds optional Microsoft Lists integration.** Follow the [list creation and permission guide](docs/SHAREPOINT.md) to enable personal settings, shared contact cards and scheduled campaigns. The same template renders every signature. Personal fields remain in the employee's private list item when ICT updates the template. The add-in uses delegated `User.Read` and, when connected, delegated `Lists.SelectedOperations.Selected`. It never needs `User.Read.All`.

**The XML remains at 1.1.0.0.** If the tenant already has that manifest, keep it. For older installations, [download the XML](https://b1ts-admin.github.io/Outlook-Signature-De-Oever/manifest.xml) and [update the existing add-in](docs/DEPLOYMENT.md#update-an-existing-installation) to expose shared mailboxes and calendar commands. Keep the assignment on employees' primary mailboxes.

## First installation

The [GitHub Pages project](https://b1ts-admin.github.io/Outlook-Signature-De-Oever/) targets Outlook on the web and new Outlook for Windows. The add-in uses an add-in-only XML manifest. The same source can build a root site later.

**Set the public tenant and client IDs before deploying to Microsoft 365.** With both IDs absent, Pages publishes an example with fictional data, a setup message in the task pane and inactive events. There is no sign-in, profile request, signature insertion or send restriction in this state. Supplying only one ID fails the build.

1. [Register the single-tenant SPA](docs/DEPLOYMENT.md#1-register-the-application) in Microsoft Entra ID. Start with delegated Microsoft Graph `User.Read`. Leave `SHAREPOINT_CONFIG` empty until the [three lists are secured](docs/SHAREPOINT.md).
2. Set `ENTRA_TENANT_ID` and `ENTRA_CLIENT_ID` under **Settings → Secrets and variables → Actions → Variables** in this repository. Run **Actions → Publish GitHub Pages → Run workflow** on `main`. Check the verification job.
3. [Download the generated XML](https://b1ts-admin.github.io/Outlook-Signature-De-Oever/manifest.xml) after that run and upload it in the Microsoft 365 admin center. [Pilot](docs/TESTING.md) with a small employee group first.

No client secret, authentication certificate, mailbox-wide Graph permission, backend, database, Power Automate flow or signature service is required. All static build values are public.

## What employees see

- New personal messages, replies and forwards get a signature through Outlook's `setSignatureAsync`. The message body is never replaced.
- An all-internal audience gets the short signature. No recipients, uncertain addresses, lists or an external recipient in To, Cc or Bcc select the full signature, including the banner and corporate disclaimer.
- The **Handtekeningen** command gives an nl-BE preview, profile warnings, sign-in when required, refresh and manual insertion. Both HTML and plain text are supported.
- Smart Alerts checks personal email at send time. The default `PromptUser` mode lets the employee correct a problem or continue.
- For a shared sender, open **Apps → Handtekeningen** and choose **Gedeeld postvak** or **Mijn handtekening**. This works from a shared From address, an **Open another mailbox** tab on the web or a shared account in new Outlook. The shared option uses the approved team contact card when available and falls back to the Outlook name and address. The employee chooses when to insert, and the sender stays unchanged.
- With Lists enabled, **Mijn instellingen** saves work hours, a temporary absence, a Bookings link and a short note for personal signatures. Employees control the audience of their additions. ICT can enable, schedule or end an organisation-wide campaign in SharePoint.
- Organisers can insert from the same pane in the full calendar editor, including appointments with no attendees and editable shared calendars. Calendar insertion is manual. The add-in never saves or sends an appointment.

## Local development

Use Node.js 24 LTS (24.14 or later in the 24.x line) and npm. From the repository root in PowerShell, run

```powershell
npm.cmd ci --ignore-scripts
npm.cmd run check
npm.cmd run test:browser
```

The browser suite uses an installed Chrome or Chromium and simulated Outlook and Microsoft endpoints. No tenant is required. `npm run check` performs strict type checking, ESLint, Prettier, Vitest and development and production-style builds in `build/`. The tests use fixed synthetic settings so administrators can customise the deployment independently.

Copy `.env.example` to the ignored `.env` and set the three public values for authenticated local builds. Then run

```powershell
npm.cmd run build:release
.\scripts\Start-Local.ps1 -TrustLocalCertificate
```

The second command is optional and Windows-only. It starts the local HTTPS test site with a short-lived TLS certificate. [Windows setup, alternative PEM setup and cleanup](docs/DEPLOYMENT.md#5-test-locally-over-https) describe trust and removal. Running a development build replaces `dist/` with localhost files. Rebuild a release before uploading a production manifest.

## Repository map

| Area                                                    | Purpose                                                                                    |
| ------------------------------------------------------- | ------------------------------------------------------------------------------------------ |
| [config/settings.json](config/settings.json)            | Public defaults, stable add-in UUID, labels, event modes, domains and versions             |
| [manifest](manifest) and [scripts](scripts)             | One XML template, build and deployment verification, local HTTPS and PowerShell            |
| [src/auth](src/auth)                                    | MSAL Browser, NAA, interactive Office dialog, tenant checks and Graph                      |
| [src/sharepoint](src/sharepoint)                        | Selected list requests, ownership checks and version-checked personal edits                |
| [src/domain](src/domain)                                | Profile alignment, sender and audience policies, corporate copy, HTML and text, validation |
| [src/events](src/events) and [src/outlook](src/outlook) | Event completion, Smart Alerts and Office.js adapter                                       |
| [src/taskpane](src/taskpane) and [src/web](src/web)     | Employee interface and public help site                                                    |
| [tests](tests)                                          | Offline tests, browser tests and the simulated Office host                                 |
| [.github/workflows](.github/workflows)                  | Pull request checks and verified Pages publication                                         |

The add-in uses the Microsoft-hosted production Office.js library. Assets, font files, the application and dependency notices are served from the Pages site. No analytics or tracking scripts are added. See [data handling and limitations](docs/DESIGN.md#data-boundaries) before rollout.
