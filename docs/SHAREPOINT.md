# SharePoint setup and permission management

This guide enables **Mijn instellingen**, shared team contact cards and scheduled signature campaigns for Outlook on the web and new Outlook for Windows. Microsoft Lists stores the records in a dedicated SharePoint Online site in your tenant. The existing signature continues to work while `SHAREPOINT_CONFIG` is empty.

**Keep the Outlook app at two delegated Microsoft Graph permissions.** `User.Read` reads the signed-in employee's own directory profile. `Lists.SelectedOperations.Selected` limits list access to explicitly assigned resources. Do not grant the Outlook application `User.Read.All`, `Sites.Read.All`, `Sites.ReadWrite.All`, `Sites.FullControl.All` or any application permissions. No Graph mail or calendar permission is needed.

| List on the private site        | Outlook app role | Ordinary employees                                      | Maintainers                                                  |
| ------------------------------- | ---------------- | ------------------------------------------------------- | ------------------------------------------------------------ |
| **Persoonlijke handtekeningen** | `write`          | **Contribute**, with both item-level restrictions below | Only trusted site or list owners can manage all records      |
| **Gedeelde postvakken**         | `read`           | **Read**                                                | Approved ICT or team contact editors get **Contribute** here |
| **Handtekeningcampagnes**       | `read`           | **Read**                                                | Approved communications editors get **Contribute** here      |

Entra consent, the three resource grants and SharePoint user permissions are independent. In delegated mode the app can do only what both the app and that user may do. The resource grant uses the Outlook **Application (client) ID**. An app grant with `write` on the personal list is list-wide. **SharePoint's own-item restrictions are essential.** The filter in the add-in provides a further check. A privileged site administrator can still access all personal items. Only put ordinary work information in these lists.

## 1. Prepare the site and groups

1. In the SharePoint admin center, go to **Active sites → Create**. Create a dedicated communication site with a short address such as `https://YOURTENANT.sharepoint.com/sites/Handtekeningen`. An existing private, dedicated site under `/sites/` or `/teams/` also works. Use a single site name containing letters, digits, hyphens or underscores for the script.
2. Keep the **Owners** group small. Give the setup operator Full Control of this site. Start with only administrators having access and remove broad grants such as **Everyone except external users**. Set external sharing to **Only people in your organization**. Under **Site permissions → Change how members can share**, choose the option that allows only owners to share files, folders and the site. Review existing sharing links and access requests.
3. Prepare an employee security group, initially containing two ordinary pilot users. Optionally use separate contact-editor and campaign-editor groups. Do not make staff site members with **Edit**. Permissions are additive. A second membership can silently give a user more access.
4. Locate the directory tenant ID and the existing Outlook **Application (client) ID** under **Entra → App registrations → De Oever Handtekeningen → Overview**. Neither the XML add-in UUID nor the enterprise application's object ID can be used as the client ID.

## 2. Add the delegated permission in Entra

1. Open the **existing** single-tenant Outlook registration. Go to **API permissions → Add a permission → Microsoft Graph → Delegated permissions**.
2. Search for `Lists.SelectedOperations.Selected`, select it and choose **Add permissions**. Keep `User.Read`. If you previously added `User.Read.All`, remove it from this registration and review **Enterprise applications → De Oever Handtekeningen → Permissions** for outstanding admin or user consents. [Revoke obsolete consent](https://learn.microsoft.com/en-us/entra/identity/enterprise-apps/manage-application-permissions) and re-consent the required scopes if necessary. Removing a requested permission from the registration alone may leave an old grant active.
3. Review the complete permission list, then **Grant admin consent** in the organisation's tenant. Leave all authentication, MFA and Conditional Access policies in force. A consented Selected scope gives no list access until step 5.
4. In **Enterprise applications → Users and groups**, assign the intended employee group first. For group-restricted access, set **Properties → Assignment required? → Yes**. Align this membership with deployment to employees' primary mailboxes in **Microsoft 365 → Integrated apps**. Keep any existing production assignments during an upgrade. Limiting the Entra group to two pilots on a live installation would also disable their colleagues' profile sign-in.

The existing [SPA redirect URIs](DEPLOYMENT.md#1-register-the-application) stay unchanged. No extra redirect is needed for the lists. Exchange mailbox delegation and calendar editor rights remain separate.

## 3. Create empty lists

Download the [source ZIP](https://github.com/b1ts-admin/Outlook-Signature-De-Oever/archive/refs/heads/main.zip), extract it and open **PowerShell 7.2 or newer** in the folder containing `scripts`. Review [Setup-SharePoint.ps1](../scripts/Setup-SharePoint.ps1). The script uses Microsoft Graph v1.0, never reads list items and never creates employee rows. It can also [check manually created lists](#manual-column-reference).

### Administrator login

The setup script runs under a **separate delegated administrator session**. It supports the Microsoft Graph PowerShell client and an optional dedicated setup client. No login password, client secret, certificate or token goes into the script or GitHub.

| Mode     | Delegated scope used by the setup operator | Effect                                                                      |
| -------- | ------------------------------------------ | --------------------------------------------------------------------------- |
| `Plan`   | None                                       | Prints the intended list definitions offline                                |
| `Create` | `Sites.Manage.All`                         | Creates missing lists, checks existing columns and unique keys              |
| `Grant`  | `Sites.FullControl.All`                    | Creates the three selected-list assignments after preflight                 |
| `Verify` | `Sites.Read.All`                           | Checks schema and the named app roles, then prints the public configuration |
| `Revoke` | `Sites.FullControl.All`                    | Removes this client's matching list grants from the three named lists       |

These administrator scopes are broad. They apply across sites the operator is authorised to access. Choose a setup account with Full Control of the dedicated site and minimal other site rights. An Entra administrator may need to approve the administrator client's scopes first. Granting Selected permissions requires [permission to manage the target resource](https://learn.microsoft.com/en-us/graph/permissions-selected-overview). The Outlook registration must never be used for this setup session.

**Recommended isolation** is a separate, temporary single-tenant public client registration for setup, assigned only to the operator. Follow [Microsoft's custom Graph PowerShell client instructions](https://learn.microsoft.com/en-us/powershell/microsoftgraph/authentication-commands) using a **Mobile and desktop applications** redirect of `http://localhost` and the Windows broker redirect `ms-appx-web://Microsoft.AAD.BrokerPlugin/SETUP_CLIENT_ID` for WAM. Add only the administrator delegated scopes in the table for the modes you will use. Require assignment and assign the operator. Use its client ID for `SetupClientId` below. If your organisation already governs the standard Microsoft Graph PowerShell client for administration, omit that line to use it instead.

```powershell
Install-Module Microsoft.Graph.Authentication -Scope CurrentUser
.\scripts\Setup-SharePoint.ps1 -Mode Plan

$setup = @{
    TenantId      = 'YOUR_ENTRA_TENANT_ID'
    AddinClientId = 'YOUR_OUTLOOK_ENTRA_CLIENT_ID'
    SiteUrl       = 'https://YOURTENANT.sharepoint.com/sites/Handtekeningen'
    SetupClientId = 'YOUR_SEPARATE_ADMIN_CLIENT_ID'
}

.\scripts\Setup-SharePoint.ps1 @setup -Mode Create -WhatIf
.\scripts\Setup-SharePoint.ps1 @setup -Mode Create
```

Replace the placeholders before running the live commands. Each online mode signs in interactively with a process-scoped context and disconnects on exit. `-WhatIf` still needs administrator sign-in and reads site metadata. It skips SharePoint writes. Entra can still prompt for consent, so review the application and delegated scope. `Plan` works completely offline. `Create` can be repeated after a partial run. It stops on a conflicting schema and leaves existing columns and data intact. If a freshly created column has not propagated yet, allow time for SharePoint and run `Create` again. If a setting is missing, use the reference below to correct that column in the list and rerun.

### No sign-in window on Windows

If `Connect-MgGraph` reports `InteractiveBrowserCredential authentication failed` before any list output, the script has not called SharePoint. That message alone does not identify the cause. The Windows Web Account Manager (WAM) prompt, local module dependencies and the administrator app configuration can all affect sign-in.

1. Use the latest [setup script](../scripts/Setup-SharePoint.ps1) from the source ZIP. Replace your old copy if `(Get-Command .\Setup-SharePoint.ps1).Parameters.ContainsKey('SignIn')` returns `False` from the `scripts` folder.
2. With a separate `SetupClientId`, open **Entra → App registrations → your setup app → Authentication → Mobile and desktop applications**. Confirm that `http://localhost` is registered for the system browser. For WAM, also register `ms-appx-web://Microsoft.AAD.BrokerPlugin/SETUP_CLIENT_ID` with the setup app's actual Application (client) ID. Leave the Outlook SPA registration alone.
3. Check that the signed-in operator is assigned to the setup enterprise application if assignment is required. For `Create` the setup app needs delegated Microsoft Graph `Sites.Manage.All`. Keep these administrator scopes off the Outlook app.
4. In PowerShell 7, from the **scripts** folder, use the same `$setup` hashtable as above. The next command chooses the normal system browser for each setup mode in this session.

```powershell
$setup['SignIn'] = 'Browser'
.\Setup-SharePoint.ps1 @setup -Mode Create -WhatIf
```

Wait for **Sign-in and site read succeeded**. Confirm that the proposed lists are on the intended site. Then run `.\Setup-SharePoint.ps1 @setup -Mode Create`. Continue with [step 4](#4-secure-the-human-permissions-before-granting-the-app-access). From the repository root use `.\scripts\Setup-SharePoint.ps1` instead. You can also pass `-SignIn Browser` on an individual command. To return to the SDK default set `$setup['SignIn'] = 'Default'`.

Microsoft's [browser selection option](https://learn.microsoft.com/en-us/powershell/module/microsoft.graph.authentication/set-mggraphoption?view=graph-powershell-1.0) is persistent and works only with a custom client ID. Browser mode temporarily sets the current user's Graph PowerShell preference and restores it immediately after sign-in, even on failure. Avoid simultaneous Graph PowerShell sign-ins during that prompt. If you forcibly terminate PowerShell during the prompt, check `Get-MgGraphOption` in a new session. If the previous `DisableLoginByWAM` value was `False`, restore it using `Set-MgGraphOption -DisableLoginByWAM $false`. No Windows account or organisational security policy is changed.

#### If the retry still fails

- Check the loaded module with `(Get-Command Connect-MgGraph).Module.Version`. If browser selection is unavailable or dependencies conflict, install the current module in a clean PowerShell 7 session with `Install-Module Microsoft.Graph.Authentication -Repository PSGallery -Scope CurrentUser -Force`. Close the shell, start `pwsh -NoProfile`, restore `$setup` and retry. The browser preference and parameter binding were tested with Microsoft.Graph.Authentication 2.42.0.
- In **Entra ID → Monitoring & health → Sign-in logs**, filter by the setup application, account and attempt time. Check the failure reason and Conditional Access result. If no entry appears, check the local browser and module before changing permissions. The script displays only recognised error codes and fixed guidance. For support, share only the `AADSTS` number and module version. Keep error dumps, tokens, claims and sign-in codes private.
- `AADSTS50011` points to the redirect URI, `AADSTS50105` to assignment, `AADSTS65001` to consent and `AADSTS53003` to a Conditional Access block. Meet the indicated policy requirements. A subsequent SharePoint HTTP 403 means the login completed and you should check the operator's site rights and the requested delegated scope.
- Only if your organisation already permits [device code sign-in](https://learn.microsoft.com/en-us/entra/identity/conditional-access/policy-block-authentication-flows) and the administrator client supports it, you may choose `$setup['SignIn'] = 'DeviceCode'` and repeat the dry run. This uses [Connect-MgGraph -UseDeviceCode](https://learn.microsoft.com/en-us/powershell/module/microsoft.graph.authentication/connect-mggraph?view=graph-powershell-1.0). Use only the code your own PowerShell command generates. Never share it. The script never switches methods automatically. Keep MFA and Conditional Access enforced and leave public client flows disabled on the Outlook app.

## 4. Secure the human permissions before granting the app access

The script deliberately leaves human access and item-level privacy to SharePoint. Configure these controls **before** giving employees access.

### Restrict the personal list first

1. Open **Site contents → Persoonlijke handtekeningen → Settings (gear) → List settings → Advanced settings**.
2. Under **Item-level Permissions**, set **Read access → Read items that were created by the user**. Set **Create and Edit access → Create items and edit items that were created by the user**. Save. In a Dutch tenant, look under **Lijstinstellingen → Geavanceerde instellingen → Machtigingen op itemniveau**.
3. For this list, disable attachments, comments and inclusion in search results where practical. Decide on version history and retention with your privacy administrator. Old versions may retain a deleted note. If item-level settings are unavailable, stop rollout and check the generic list type and your owner permissions.
4. Go to **List settings → Permissions for this list → Stop Inheriting Permissions** if it still inherits. Keep the trusted Owners group with Full Control. Remove copied Members, Visitors, organisation-wide access, direct user grants and sharing links that do not belong on the list. Only change permissions on this list. Avoid removing the last owner.
5. Give the pilot employee group **Contribute** (Dutch **Bijdragen**) directly on this list using **Grant Permissions → Show Options**. Clear **Send an email invitation** if appropriate. Standard Contribute permits deleting one's own items. For tighter control, copy Contribute into a custom permission level without Delete Items and Delete Versions. Retain View Items, Add Items and Edit Items.
6. Verify through **Check Permissions** for an ordinary employee. **Edit**, **Design**, **Full Control**, **Manage Lists** or **Override List Behaviors** can defeat the intended isolation. Remove any second path to such rights. Employees need only the Limited Access that SharePoint adds at parent levels for list navigation. A filtered view or a hidden column cannot enforce isolation.

Each employee must create their own item by choosing **Mijn instellingen → Opslaan**. An administrator-created personal row has the wrong SharePoint creator. The add-in checks the creator as well as the employee object ID. Avoid manual edits to `SignatureOwner`.

### Restrict the two administration lists

Repeat **List settings → Permissions for this list → Stop Inheriting Permissions** for **Gedeelde postvakken** and **Handtekeningcampagnes**. Remove excessive copied permissions. Keep trusted Owners, grant the employee group **Read** (Dutch **Lezen**) on both and grant **Contribute** only to the relevant editor group on its list. Leave normal read-all-items access on these two lists. A contact editor does not need to be a site owner or a campaign editor.

**All authorised readers can see all team cards and campaign rows**, including disabled and future rows, through SharePoint. Keep them free of private employee numbers, delegate rosters, credentials and embargoed content. Restrict campaign editors carefully because a change can affect outgoing mail across the organisation.

## 5. Grant the app access to these lists only

After reviewing the preceding settings, keep the same `$setup` values in PowerShell.

```powershell
.\scripts\Setup-SharePoint.ps1 @setup -Mode Grant -PermissionsReviewed -WhatIf
.\scripts\Setup-SharePoint.ps1 @setup -Mode Grant -PermissionsReviewed
$publicConfig = .\scripts\Setup-SharePoint.ps1 @setup -Mode Verify
$publicConfig
```

The script checks the tenant and site, matches exact list names and checks the expected internal columns, indexes and unique keys. It reads existing grants before making changes. It creates a missing grant with `POST /v1.0/sites/{site-id}/lists/{list-id}/permissions`, the add-in's client ID in `grantedToV2.application.id` and the role from the table. An existing grant with a different role requires manual review. Repeat `Grant` to resume a partial setup. The presence of an application identity in this list assignment is necessary for delegated Selected scopes too. The add-in still requires a signed-in employee.

**Recheck human permissions after granting.** Selected assignments on lists can break inheritance. Confirm the current owners, employee groups and both personal item-level settings again. `Verify` checks these three application grants and the schema. It cannot certify user permissions, group membership, tenant consent or the absence of other grants elsewhere. Use an Outlook registration dedicated to this add-in.

### Test privacy with two ordinary accounts

Use separate browser profiles for two pilot users A and B. Neither should be a site owner, site collection administrator or list maintainer.

1. Before enabling the add-in integration, have each create a disposable item directly in **Persoonlijke handtekeningen**. Use `Pilot A` and `Pilot B` as titles and distinct temporary values `pilot-a` and `pilot-b` for `SignatureOwner`. Use fictional notes only.
2. Both should see and edit their own item. Have A try B's direct item URL and B try A's URL. Use the existing form URL without creating a sharing link. Each must be denied access to the other's item. Each must still be able to read both administration lists and must be unable to add, change or delete items there.
3. Test an editor separately. Only the assigned administration list should allow changes. Check that the editor still cannot read another employee's personal item. Check that a user outside the groups has no list access.
4. Remove the disposable items. A trusted owner can remove them if the employee role lacks Delete Items. Do not pre-populate real staff records. If any isolation check fails, correct the permissions before continuing.

## 6. Enable the connection on GitHub Pages

1. Copy the **single JSON line** printed by `$publicConfig`. It contains `siteId` (SharePoint hostname and two GUIDs), `personalListId`, `sharedListId` and `campaignListId`. The [example with fictitious IDs](../tests/fixture-sharepoint.json) shows its shape. These identifiers become **public** in the compiled site. They grant no access by themselves. List items and user details stay out of GitHub.
2. In [Settings → Secrets and variables → Actions → Variables](https://github.com/b1ts-admin/Outlook-Signature-De-Oever/settings/variables/actions) select **New repository variable**. Name it `SHAREPOINT_CONFIG`. Paste the JSON object as the value, without outer quotes, a variable assignment or PowerShell output. Keep the existing `ENTRA_CLIENT_ID` and `ENTRA_TENANT_ID`.
3. Run [Actions → Publish GitHub Pages → Run workflow](https://github.com/b1ts-admin/Outlook-Signature-De-Oever/actions/workflows/deploy.yml) on `main`. Changing a variable alone does not publish a new site. Wait for the verification job. For a local test you can instead set `$env:SHAREPOINT_CONFIG = $publicConfig` before building, with a matching tenant and app grant.
4. Close and reopen Outlook tabs or restart new Outlook for Windows. The XML stays at `1.1.0.0`. Only [earlier manifests need updating](DEPLOYMENT.md#update-an-existing-installation) for shared mailboxes and appointment commands. The app remains assigned to employees' primary mailboxes.
5. In Outlook, repeat the two-user test with **Mijn instellingen → Opslaan**. Reopen the pane and verify that each employee sees their own additions. Check automatic personal mail, a shared **From** address, a separate shared mailbox tab, a meeting and an appointment without attendees. Test with both an internal recipient and an external test recipient. Test the fallback for an unlisted shared address.
6. Extend the SharePoint permissions, Entra assignments and Microsoft 365 assignments to the intended employee groups after the pilot. On an already deployed site the variable is global. Users without list access will see a warning and keep their basic signatures. Use a separate test deployment if a production-wide pilot would be disruptive.

When finished, disconnect any remaining administrative session. Disconnecting PowerShell does **not** revoke consent. Revoke the temporary administrator client's grants or remove its registration when no longer needed. For a shared Microsoft Graph PowerShell client, coordinate any revocation with the other administrators who depend on it. Do not revoke the two Outlook runtime permissions during normal use.

## Day-to-day operation

### Maintain one corporate template

The central renderer lives in [signature.ts](../src/domain/signature.ts) with the corporate text in [brand.ts](../src/domain/brand.ts). Change the permanent layout there, increment `SIGNATURE_TEMPLATE_VERSION` in [settings.json](../config/settings.json) and publish `main`. Existing list items are preserved. For a holiday, use the campaigns list below. An ordinary campaign or team-card edit needs no new build, XML or Entra change.

ICT controls employee fields through `PERSONAL_FEATURES` in [settings.json](../config/settings.json). Remove any of `hours`, `absence`, `bookings` or `note` to suppress that feature. After publishing, the pane omits the control and the renderer ignores the field. Edits to other fields leave its stored value intact. Re-enable the feature to use that value again. An empty array disables personal reads and the editor. Free-form HTML and employee changes to the corporate disclaimer are outside the editor.

### Schedule a Christmas campaign

Create an item in **Handtekeningcampagnes**. Start disabled, review the public image and destination in a signed-out browser, then turn **Enabled** on. A greeting alone works and keeps the normal external banner.

| Column    | Example value                                                           |
| --------- | ----------------------------------------------------------------------- |
| Title     | `Eindejaar 2026`                                                        |
| Enabled   | Yes after review                                                        |
| StartDate | `2026-12-15`                                                            |
| EndDate   | `2027-01-03`                                                            |
| Priority  | `50`                                                                    |
| Audience  | `Extern`                                                                |
| Greeting  | `Fijne feestdagen en een gelukkig nieuwjaar!`                           |
| BannerUrl | Leave empty, or paste your approved, publicly reachable PNG or JPEG URL |
| BannerAlt | `De Oever wenst je fijne feestdagen`                                    |
| LinkUrl   | `https://www.deoever.be/`                                               |
| LinkLabel | `Ontdek De Oever`                                                       |

- Enter dates as single-line text in `YYYY-MM-DD` form. Both dates are inclusive in **Europe/Brussels**, including daylight saving. The example runs from 15 December through 3 January. From 4 January the next eligible campaign or standard template takes over. Blank boundaries are open-ended. A holiday does not repeat annually unless you schedule another row or change its dates.
- The highest priority wins. Ties use the most recent start date, then the lowest numeric list item ID. At most one campaign is used. **Enabled = No** takes the campaign out of the rotation. Leave the old image publicly available so sent messages can still display it. Use a new filename for each new design.
- `Intern`, `Extern` and `Beide` control the recipient group. A mixed audience, unknown address, distribution list or empty recipient set counts as external. A manual layout override cannot expose internal-only additions to a currently external audience. An internal campaign can add a banner to the short layout. A campaign banner replaces the standard external image. If a link is present, the custom banner and link label are clickable. Plain-text mail includes the destination as text.
- Images must be public, served over HTTPS, end in `.png`, `.jpg` or `.jpeg` and have no query string or fragment. A private SharePoint file URL generally cannot be opened by recipients. Default approved hosts for campaign images and links are `www.deoever.be` and `deoever.be`. ICT can change the exact host lists in settings. Avoid trackers, personalised URLs, open redirects and confidential material. Remove metadata from images before publishing.
- To host a public image with this add-in, put a file up to 1 MiB named for example `assets/campaign-winter-2026.png` in the repository. Use lowercase letters, digits and hyphens after `campaign-`. Publish and verify the image before using `https://b1ts-admin.github.io/Outlook-Signature-De-Oever/assets/campaign-winter-2026.png`. That example file is not bundled. The add-in accepts its own deployed assets in addition to the configured image hosts.

Changes are picked up when the add-in generates a signature or refreshes the preview. Use **Vernieuwen** for a pane already open. The personal email send check re-evaluates the campaign and can warn about a stale signature. It never rewrites the body at send time. Existing drafts, shared messages and appointments may require manual replacement. No job edits sent mail or existing calendar entries.

### Maintain shared contact cards

Create a row in **Gedeelde postvakken** with **Title** set to the approved team name and `MailboxAddress` set to the exact lowercase SMTP address shown by Outlook. Enter only approved work details. Enable after review. Enter a separate card for another actual From address if needed. No directory-wide lookup, mailbox membership query or automatic staff synchronisation runs.

For multiple locations use `Noord | Zuid`, `Straat 1 | Straat 2` and `3500 | 3600` in the matching fields. Preserve empty segments. For a phone belonging only to the second location use ` | 089 00 00 00`. The original `F:`, `M:` and `N:` leading contact labels remain configurable in `CONTACT_LABELS`. An unlabelled mobile number uses `M:` and a landline uses `T:`. An incomplete or disabled card falls back to Outlook's name and address if no usable record is found.

In a shared draft, **Gedeeld postvak** uses the team card without any employee additions. **Mijn handtekening** explicitly selects the employee's profile and their own eligible additions. Both choices can include the central campaign. The Outlook sender stays unchanged.

### Employee settings and limitations

Employees choose **Mijn instellingen** in the task pane. The audience defaults to internal colleagues. Employees may save their hours, an optional date range with optional times, a Bookings link and a short note. Blank fields clear the corresponding value. The notice expires from new signatures after the final minute or day in Belgian time. Its text remains in the list until cleared. It never changes Exchange automatic replies, a calendar or the underlying Entra profile. Employees should keep health details and other sensitive information out of all fields.

Use an approved Microsoft Bookings URL, for example `https://outlook.office.com/bookwithme/user/EXAMPLE`. ICT controls the exact Bookings hosts through `BOOKING_HOSTS`. The add-in validates the destination format but cannot verify page ownership or availability. Test the actual booking link. In a long-open draft, refresh and reinsert after changing settings. For a calendar item, remove the previous signature before inserting another. Always recheck the recipients before sending, especially in shared drafts and appointments. Recipient rules apply when a signature is generated. They cannot control later forwarding, editing or copying.

## Manual column reference

To create these lists without `Create`, choose **Site contents → New → List → Blank list** on the private site. Use the three exact display names below. Keep the built-in `Title` column (it can appear as **Titel**). Create every other column with its **exact internal name** at creation. Avoid spaces and automatic renaming. Renaming a display label later does not change the internal name. Use **List settings → Columns** to inspect a column's `Field=` parameter.

All columns are optional unless marked required. Use single-line text for dates so SharePoint will preserve an exact Belgian date or minute independent of the site's time zone. **Long text** means **Multiple lines of text → Plain text**, with append changes disabled. Do not select rich text, hyperlink, person or date columns. For unique keys set **Require that this column contains information** and **Enforce unique values** to Yes. Accept the index prompt and confirm under **Indexed columns**.

### Persoonlijke handtekeningen

| Internal name    | SharePoint type  | Rule                                                                |
| ---------------- | ---------------- | ------------------------------------------------------------------- |
| `Title`          | Existing text    | Add-in supplies `Mijn handtekening`                                 |
| `SignatureOwner` | Single line, 36  | Required, indexed and unique. Lowercase employee Entra object ID    |
| `Audience`       | Choice, single   | Required. `Intern`, `Extern`, `Beide`. No fill-in. Default `Intern` |
| `WorkHours`      | Single line, 120 | Plain work schedule                                                 |
| `AbsenceStart`   | Single line, 16  | `YYYY-MM-DD` or `YYYY-MM-DDTHH:mm`                                  |
| `AbsenceEnd`     | Single line, 16  | Same format. Both dates are needed for a notice                     |
| `AbsenceText`    | Single line, 180 | Optional replacement for the generated notice                       |
| `BookingUrl`     | Long text        | Approved HTTPS Bookings URL, up to 2048 characters                  |
| `PersonalNote`   | Single line, 180 | Plain text                                                          |

### Gedeelde postvakken

| Internal name                                                                            | SharePoint type                | Rule                                                    |
| ---------------------------------------------------------------------------------------- | ------------------------------ | ------------------------------------------------------- |
| `Title`                                                                                  | Existing text                  | Team name                                               |
| `MailboxAddress`                                                                         | Single line, 255               | Required, indexed and unique. Lowercase SMTP address    |
| `Enabled`                                                                                | Yes/No                         | Default No                                              |
| `JobTitle`                                                                               | Single line, 255               | Role or service                                         |
| `OfficeLocation`, `StreetAddress`, `PostalCode`, `City`, `BusinessPhones`, `MobilePhone` | Six separate long text columns | Up to 1024 characters each. Use the same location order |

### Handtekeningcampagnes

| Internal name          | SharePoint type                    | Rule                                                                |
| ---------------------- | ---------------------------------- | ------------------------------------------------------------------- |
| `Title`                | Existing text                      | Internal campaign name                                              |
| `Enabled`              | Yes/No                             | Default No                                                          |
| `StartDate`, `EndDate` | Two separate single lines, 10 each | `YYYY-MM-DD`, inclusive                                             |
| `Priority`             | Number                             | Whole number, 0 to 999. Default 0                                   |
| `Audience`             | Choice, single                     | Required. `Intern`, `Extern`, `Beide`. No fill-in. Default `Intern` |
| `Greeting`             | Single line, 200                   | Plain text                                                          |
| `BannerUrl`            | Long text                          | Public image URL, up to 2048 characters                             |
| `BannerAlt`            | Single line, 150                   | Accessible image description                                        |
| `LinkUrl`              | Long text                          | Approved HTTPS destination, up to 2048 characters                   |
| `LinkLabel`            | Single line, 80                    | Defaults to `Meer informatie`                                       |

Populate at least one of `Greeting`, `BannerUrl` or `LinkUrl` for each enabled campaign. Keep this list small. The client follows up to ten Graph pages and uses a bounded read deadline. Archive old records outside the three connected lists as appropriate. Return to [step 4](#4-secure-the-human-permissions-before-granting-the-app-access) for user permissions and [step 5](#5-grant-the-app-access-to-these-lists-only) for the application grants.

## Troubleshooting, review and rollback

| Symptom                     | Check                                                                                                                                                                                                                                                                                                   |
| --------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| No **Mijn instellingen**    | Check the published workflow, the four IDs, enabled personal fields and the selected signer profile. The lists require Nested App Authentication. The Office dialog fallback supports the basic profile only.                                                                                           |
| Access warning or HTTP 403  | Check the signed-in employee's group assignment, actual user permissions on each list, tenant consent for the delegated Selected scope and the three list grants. Use **Aanmelden** for an interactive challenge. Never broaden the app to all sites as a workaround.                                   |
| Schema or filter error      | Confirm the internal names and list types. In particular check `SignatureOwner` and `MailboxAddress` are indexed, required and unique. Confirm the list belongs to the configured site.                                                                                                                 |
| Employee cannot save        | Verify Contribute and item-level settings. Inspect **Created By** for a mismatched or administrator-created item. A unique key can also be occupied by an incorrect row hidden from this employee. Have a trusted owner resolve it under the retention policy. The employee must create their own item. |
| Concurrent modification     | Reload with **Vernieuwen**, check the latest values and reapply the intended change. The app checks the original item and sends `If-Match` on update. It avoids unconditional overwrites.                                                                                                               |
| Shared details missing      | Verify the actual SMTP address, enabled row, accepted internal domains, selected signer and approved company details. This feature does not synchronise Exchange contacts.                                                                                                                              |
| Missing campaign            | Check **Enabled**, ISO dates, priority, audience, URL hosts and the image in a signed-out browser. Outlook can block images. Malformed campaign rows are omitted.                                                                                                                                       |
| Setup cannot obtain consent | Use the correct administrator client and tenant. Check operator ownership on the dedicated site, delegated Graph scopes in the administrator table and your tenant policy.                                                                                                                              |
| Lost or excessive access    | Remove any unwanted group memberships, direct sharing and inherited rights. Recheck item-level restrictions with A and B. Re-run `Verify` and retest after any role, site or list change.                                                                                                               |

For a quick operational rollback, remove `SHAREPOINT_CONFIG` and rerun **Publish GitHub Pages**. This returns the add-in to basic mode once caches refresh and preserves all three lists. If immediate containment is necessary, revoke the resource grants and restrict the affected SharePoint user permissions as well. A code rollback alone does not revoke access. After restoring permissions, rerun `Grant` and `Verify` before reconnecting.

```powershell
.\scripts\Setup-SharePoint.ps1 @setup -Mode Revoke -WhatIf
.\scripts\Setup-SharePoint.ps1 @setup -Mode Revoke -Confirm
```

Revoke targets the supplied Outlook client ID on the three named lists and leaves all list contents in place. If a list was renamed or moved, review its original ID and application grants separately. For permanent retirement, remove the delegated Selected permission and revoke its outstanding consent in Entra. Retain `User.Read` if basic signatures remain in use. Follow your organisation's rules for departed employee records, version history and retention.

## Microsoft references

- [Selected permissions, resource assignment, inheritance and delegated intersection](https://learn.microsoft.com/en-us/graph/permissions-selected-overview)
- [Create a list](https://learn.microsoft.com/en-us/graph/api/list-create?view=graph-rest-1.0) and [column definitions](https://learn.microsoft.com/en-us/graph/api/resources/columndefinition?view=graph-rest-1.0)
- [Grant permission on a list](https://learn.microsoft.com/en-us/graph/api/list-post-permissions?view=graph-rest-1.0) and [list permissions](https://learn.microsoft.com/en-us/graph/api/list-list-permissions?view=graph-rest-1.0)
- [Read list items](https://learn.microsoft.com/en-us/graph/api/listitem-list?view=graph-rest-1.0), [create an item](https://learn.microsoft.com/en-us/graph/api/listitem-create?view=graph-rest-1.0) and [update fields using If-Match](https://learn.microsoft.com/en-us/graph/api/listitem-update?view=graph-rest-1.0)
- [Customise permissions for a SharePoint list](https://support.microsoft.com/en-us/office/customize-permissions-for-a-sharepoint-list-or-library-02d770f3-59eb-4910-a608-5f84cc297782) and [SharePoint user permissions and permission levels](https://learn.microsoft.com/en-us/sharepoint/sites/user-permissions-and-permission-levels)
- [Microsoft Graph PowerShell delegated authentication](https://learn.microsoft.com/en-us/powershell/microsoftgraph/authentication-commands) and [review and revoke enterprise application consent](https://learn.microsoft.com/en-us/entra/identity/enterprise-apps/manage-application-permissions)
