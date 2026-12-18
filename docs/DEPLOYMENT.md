# Administrator deployment guide

Use the project's current location for the initial rollout. Keep the **Outlook add-in ID** in [settings.json](../config/settings.json) stable. The **Directory (tenant) ID** and **Application (client) ID** come from Entra. These three GUIDs serve different purposes.

## 1. Register the application

1. Sign in to the [Microsoft Entra admin center](https://entra.microsoft.com/) in Vzw De Oever's tenant. Under **Identity → Applications → App registrations**, choose **New registration**.
2. Enter **De Oever Handtekeningen**. Choose **Accounts in this organizational directory only (Single tenant)**. Register it. From **Overview**, copy **Directory (tenant) ID** and **Application (client) ID**. Do not copy the enterprise application's object ID.
3. On **Authentication**, add a **Single-page application (SPA)** platform. Register all three values in the column for the location you are deploying. If the registration form only accepts HTTPS initially, save the app first, then add the broker URI under SPA redirect URIs.
4. Leave implicit grant, public client flows and multi-tenant access off. No API exposure, application authentication certificate, app password or client secret is needed. The broker and authorization-code flow with PKCE use public clients.
5. On **API permissions**, keep **Microsoft Graph → Delegated permissions → User.Read**. Remove unrelated grants from this registration. For the optional [three-list integration](SHAREPOINT.md), also add delegated `Lists.SelectedOperations.Selected`. The add-in never requests application permissions or `User.Read.All`. MSAL may include standard OpenID Connect scopes for sign-in and renewal.
6. With a role permitted to grant consent, select **Grant admin consent for [organisation]**. Review the requested permission, confirm and verify its granted status. Consent reduces prompts. MFA, device compliance and Conditional Access remain in effect.
7. For an optional access restriction, open **Enterprise applications → De Oever Handtekeningen → Users and groups**. Assign the pilot or employee security group, then set **Properties → Assignment required? → Yes** and save. Test a direct member and a non-member. Align this group with the separate Microsoft 365 add-in deployment. An Entra assignment alone does not install an add-in.

| SPA redirect      | Current project site                                                    | Future root site                                  | Local testing                          |
| ----------------- | ----------------------------------------------------------------------- | ------------------------------------------------- | -------------------------------------- |
| NAA broker        | `brk-multihub://b1ts-admin.github.io`                                   | `brk-multihub://GITHUB_USERNAME.github.io`        | `brk-multihub://localhost:3000`        |
| Office dialog     | `https://b1ts-admin.github.io/Outlook-Signature-De-Oever/auth.html`     | `https://GITHUB_USERNAME.github.io/auth.html`     | `https://localhost:3000/auth.html`     |
| Silent SPA bridge | `https://b1ts-admin.github.io/Outlook-Signature-De-Oever/redirect.html` | `https://GITHUB_USERNAME.github.io/redirect.html` | `https://localhost:3000/redirect.html` |

Replace `GITHUB_USERNAME` with the real account name. The broker URI includes only the host and non-default port. **Never add a trailing slash or repository path to the broker URI.** The HTTPS callback paths must match exactly, including capitalisation. Outlook uses NAA when supported. The two HTTPS pages implement the task pane's fallback. Do not register a task pane URL as a substitute for those pages. Keep the redirect bridge free of a Cross-Origin-Opener-Policy header.

For production, register only the locations you control and actually use. Prefer a separate single-tenant app registration for development. Remove test URIs from production when finished. The browser and NAA trust boundary includes the entire origin, including other projects under the same Pages hostname. Protect that account with MFA and limit who can publish on it.

## 2. Configure and publish the site

The initial repository is [b1ts-admin/Outlook-Signature-De-Oever](https://github.com/b1ts-admin/Outlook-Signature-De-Oever). Its Pages source is **Deploy from a branch → gh-pages → / (root)**. Keep that setting for the current site. The generated branch is disposable site output. Never put source, employee files, unrelated web content or configuration there.

1. Go to [repository Actions variables](https://github.com/b1ts-admin/Outlook-Signature-De-Oever/settings/variables/actions). Create **repository variables** `ENTRA_TENANT_ID` and `ENTRA_CLIENT_ID` with the values from step 1. No GitHub secret or personal access token is required. These identifiers will be visible in the static JavaScript.
2. Review [the public configuration](DESIGN.md#public-settings). Make any intended organisation-wide changes in `config/settings.json` on `main`. The hosted workflow obtains `PUBLIC_BASE_URL` directly from GitHub Pages, including the project path. For local builds, provide it explicitly.
3. After changing variables, open [Actions → Publish GitHub Pages](https://github.com/b1ts-admin/Outlook-Signature-De-Oever/actions/workflows/deploy.yml), select **Run workflow**, choose `main` and start a new run. Variable edits alone do not trigger a push. A new commit on `main` also starts the workflow.
4. Wait for checks, build, publication and verification. One of the two publication jobs will be skipped depending on the Pages source. The build pins the toolchain through `.nvmrc` and `package-lock.json`. It packages only `dist/` with hidden files enabled. Branch deployment updates `gh-pages` by fast-forward and requests a Pages build. **GitHub Actions** as the Pages source uses the official Pages deployment action and OIDC instead.
5. Visit [the help page](https://b1ts-admin.github.io/Outlook-Signature-De-Oever/). Confirm the setup note has disappeared. Check the [XML manifest](https://b1ts-admin.github.io/Outlook-Signature-De-Oever/manifest.xml) and [project allowlist](https://b1ts-admin.github.io/Outlook-Signature-De-Oever/.well-known/microsoft-officeaddins-allowed.json). A green verification job compares the serving origin's files to the built artifact including the JSON, XML, scripts, artwork and MIME types.

Both missing variables intentionally produce a **setup-pending** publication. A partial set or invalid GUID fails the build. Do not remove both variables during live service. The release script always requires two real, distinct IDs. An XML file can pass schema validation while the site still lacks its Entra configuration.

The project uses GitHub-hosted runners and GitHub Pages for a public repository. Keep the deploy workflow restricted to trusted changes on `main`. For the branch source, allow the workflow to write the generated branch and request Pages builds. Do not grant the pull request job write access.

## 3. Optional Windows verification

Install Git, Node.js 24 LTS (at least 24.14) and npm. In PowerShell, clone the source once and use the exact revision published by Actions.

```powershell
git clone https://github.com/b1ts-admin/Outlook-Signature-De-Oever.git
Set-Location Outlook-Signature-De-Oever
$tenant = Read-Host "Directory (tenant) ID"
$client = Read-Host "Application (client) ID"
.\scripts\Setup.ps1 -TenantId $tenant -ClientId $client -VerifySite
```

The script installs locked dependencies, runs source checks and builds a release for the current project. Its variables are scoped to this process and restored afterwards. Omit `-VerifySite` to build before publication. For a root deployment pass `-PublicBaseUrl "https://GITHUB_USERNAME.github.io/"` after replacing the placeholder. The command writes `dist/manifest.xml`, `build/manifest.prod.xml` and `build/manifest.dev.xml`. It does not publish or change Entra or Microsoft 365.

To download the project manifest without building it locally, use

```powershell
$site = 'https://b1ts-admin.github.io/Outlook-Signature-De-Oever/'
Invoke-WebRequest -Uri ($site + 'manifest.xml') -OutFile .\De-Oever-Handtekeningen.xml
Invoke-RestMethod -Uri ($site + '.well-known/microsoft-officeaddins-allowed.json')
```

You can also use a browser to save the XML. Check that the download starts with XML and contains `<OfficeApp`. Avoid uploading an HTML error page.

## 4. Deploy through Microsoft 365

1. Complete the [pilot checks](TESTING.md). Use a small group of licensed employees with personal Exchange Online mailboxes first.
2. Sign in to the [Microsoft 365 admin center](https://admin.microsoft.com/). Under **Settings → Integrated apps**, choose **Upload custom apps** and **Office Add-in**. If your tenant presents the add-ins portal, use **Integrated apps → Add-ins → Deploy Add-in → Upload custom apps**.
3. Upload the **production XML manifest** from the verified site or release. Check the provider, URLs and permission to read and write the current item. Entra grants for the employee profile and optional SharePoint lists are separate.
4. Assign to **Specific users/groups** and select the pilot group. Complete deployment. Allow time for Microsoft 365 propagation, restart Outlook, and test new Outlook for Windows and Outlook on the web. Admin deployment is required for organisation-wide event activation. A development sideload is only a test.
5. Confirm the preview, automatic insertion, switching recipients, replies, plain text, shared signature choice, organiser commands and Smart Alerts. Check existing Outlook signature defaults and disable conflicting legacy defaults if necessary. The add-in does not change stored or roaming signatures.
6. Expand to the employee group after approval. Retire the manual distribution workflow through your own change process once the pilot is accepted. This repository does not run or modify that workflow.

### Update an existing installation

Publishing JavaScript updates the existing task pane and event bundle after client caches refresh. Custom XML changes still require a Microsoft 365 update, even if the original XML came from a URL. An installation already using manifest `1.1.0.0` needs no XML change for web release `1.2.0`. Go directly to [SharePoint setup](SHAREPOINT.md) to enable the additional features. Follow the XML steps below for an earlier installation.

1. Download [manifest.xml](https://b1ts-admin.github.io/Outlook-Signature-De-Oever/manifest.xml) after the site's verification job succeeds. For this release confirm version `1.1.0.0`, the existing ID `5c782c52-fffa-4739-9823-987cf2bcfc84`, `SupportsSharedFolders` set to `true` and an `AppointmentOrganizerCommandSurface`.
2. In [Microsoft 365 admin center](https://admin.microsoft.com/), go to **Settings → Integrated apps**, select **De Oever Handtekeningen** and choose **Update**. In tenants using the add-ins portal, first open **Add-ins**. Upload the new XML to the existing custom add-in. Check the existing assignment and finish the update.
3. Keep the add-in assigned to the **primary mailboxes of employees** who use it. Microsoft does not support installing a separate copy in a shared mailbox. Keep the current Entra application, redirects, delegated `User.Read` and Outlook `ReadWriteItem` permission. No calendar, shared-mailbox or directory Graph permissions are needed.
4. Allow the update to propagate. Close and reopen the primary and shared Outlook web tabs or restart new Outlook for Windows. Test a new draft and a new calendar item after reopening.

### Shared mailboxes and calendar access

- Check the employee's Exchange permissions for the actual tasks. Opening the whole shared mailbox normally requires **Full Access**. Sending needs **Send As** or **Send on behalf**. Calendar editing requires appropriate editor or delegate access. The add-in grants none of these rights. Employees sign in with their own work account.
- **Outlook on the web** is the primary target. Choose the account menu → **Open another mailbox** and select the shared mailbox. An existing direct shared link such as `https://outlook.cloud.microsoft/mail/shared@example.test` can open the same context. The add-in uses Office.js to identify the mailbox and never reads or parses the parent tab URL. Verify **Apps → Handtekeningen** in a new message in that tab and when changing From in the primary window.
- **New Outlook for Windows** supports an auto-mapped mailbox in the folder pane and a shared mailbox added or promoted as a full account. Verify the From field and use the same pane. Exchange and Outlook still determine whether the employee can send.
- **Calendar** uses the full event editor in organiser mode. Verify a personal appointment without attendees, a meeting invitation and an editable shared calendar. The command appears while creating or editing an event where Outlook exposes the organiser surface. It does not run in attendee read mode. No appointment send event is registered.

See the [pilot matrix and troubleshooting guide](TESTING.md#pilot-acceptance) before rolling out to all employees.

## 5. Test locally over HTTPS

The local origin is `https://localhost:3000/`. Register the three localhost redirects from the table for an authenticated test. Use a test employee in the correct tenant. Open the source directory in Windows PowerShell, then run

```powershell
npm.cmd ci --ignore-scripts
$env:ENTRA_TENANT_ID = Read-Host "Development tenant ID"
$env:ENTRA_CLIENT_ID = Read-Host "Development client ID"
.\scripts\Start-Local.ps1 -TrustLocalCertificate
```

This opt-in script creates a one-day TLS server certificate for localhost in **CurrentUser**, trusts that certificate for this Windows user, and exports an encrypted temporary PFX inside ignored `certs/`. It never uses the certificate for Entra authentication. Stop the process with Ctrl+C. Cleanup runs on normal exit. If PowerShell was forcibly terminated, use the exact thumbprint printed by the script to remove only that certificate from **Current User → Trusted Root Certification Authorities** and **Personal** in `certmgr.msc` and remove the matching subdirectory in `certs/`.

Alternatively, supply a locally trusted certificate and key in `certs/localhost.pem` and `certs/localhost-key.pem` and use `npm start`. The local server only listens on localhost, accepts GET and HEAD and serves known public build files. Rebuild and restart after changes.

Verify `https://localhost:3000/.well-known/microsoft-officeaddins-allowed.json`. Sideload `build/manifest.dev.xml` using Microsoft's [Outlook sideloading guide](https://learn.microsoft.com/en-us/office/dev/add-ins/outlook/sideload-outlook-add-ins-for-testing). Use a separate test mailbox. Development and production reuse the same add-in ID, so do not install both in one mailbox. A second independent development ID can be set in ignored `config/local.json`.

## 6. Move to a dedicated root site later

1. Create a public repository named `GITHUB_USERNAME.github.io` in the dedicated account. Copy the reviewed source including `.github/`. Keep `ADDIN_ID` unchanged. Set **Settings → Pages → Source → GitHub Actions** and add the two repository variables. Trigger the publication workflow on `main` after the source is enabled.
2. Add the three future-root SPA redirects before cutover. Update the local production base and PowerShell argument. The workflow uses the Pages root URL automatically.
3. Increment `MANIFEST_VERSION` and check the new manifest contains no old project path. Verify the following URL directly returns HTTP 200 and JSON, with no redirects or HTML substitution.

```text
https://GITHUB_USERNAME.github.io/.well-known/microsoft-officeaddins-allowed.json
```

```json
{ "allowed": ["https://GITHUB_USERNAME.github.io/events.js"] }
```

4. Run `npm.cmd run verify:site -- https://GITHUB_USERNAME.github.io/` after building with those same real settings. In the admin center, update the existing add-in's XML and retest. Retain the previous origin and redirects during the transition. Old emails can still reference old image URLs. Preserve static image availability on a controlled origin after retiring old authentication redirects.

The current project copy is under `/Outlook-Signature-De-Oever/.well-known/`. A project site cannot publish files at its host's origin root. Microsoft's [event SSO and CORS instructions](https://learn.microsoft.com/en-us/office/dev/add-ins/develop/use-sso-in-event-based-activation) scope this requirement in Outlook to classic Outlook on Windows. The current pilot uses the HTML runtime. Do not claim classic Outlook readiness from a successful `--project` check.

## Microsoft references

- [App registration](https://learn.microsoft.com/en-us/entra/identity-platform/quickstart-register-app) and [Office NAA setup](https://learn.microsoft.com/en-us/office/dev/add-ins/develop/enable-nested-app-authentication-in-your-add-in)
- [Tenant-wide delegated consent](https://learn.microsoft.com/en-us/entra/identity/enterprise-apps/grant-admin-consent) and [assigning users and groups](https://learn.microsoft.com/en-us/entra/identity/enterprise-apps/assign-user-or-group-access-portal)
- [Centralised deployment and updates](https://learn.microsoft.com/en-us/microsoft-365/admin/manage/manage-deployment-of-add-ins?view=o365-worldwide)
- [Shared mailbox installation and client behaviour](https://learn.microsoft.com/en-us/office/dev/add-ins/outlook/delegate-access) and [shared folder manifest setting](https://learn.microsoft.com/en-us/javascript/api/manifest/supportssharedfolders)
