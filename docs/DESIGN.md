# Behaviour, configuration and data handling

## Public settings

Edit [config/settings.json](../config/settings.json) for organisation-wide changes. The precedence for a local production build, from lowest to highest, is the committed settings, ignored `config/local.json`, ignored `.env` and the process environment. Only the two Entra IDs and `PUBLIC_BASE_URL` can be overridden by environment variables. A local override is a JSON object with the keys to replace. A replacement `CONTACT_LABELS` object replaces the whole map.

| Setting                      | Default or source                             | Meaning                                                                                                                              |
| ---------------------------- | --------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------ |
| `ENTRA_TENANT_ID`            | `YOUR_ENTRA_TENANT_ID`                        | Directory GUID for the single-tenant authority                                                                                       |
| `ENTRA_CLIENT_ID`            | `YOUR_ENTRA_CLIENT_ID`                        | Application GUID for the registered SPA                                                                                              |
| `ADDIN_ID`                   | `5c782c52-fffa-4739-9823-987cf2bcfc84`        | Stable Outlook identity, independent of Entra                                                                                        |
| `PUBLIC_BASE_URL`            | `https://GITHUB_USERNAME.github.io/`          | HTTPS Pages root or one project path. GitHub Actions reads the actual Pages URL. Development fixes this to `https://localhost:3000/` |
| `INTERNAL_EMAIL_DOMAINS`     | `["deoever.be"]`                              | Exact case-insensitive domains. Add other accepted domains explicitly. Subdomains are independent.                                   |
| `HELPDESK_EMAIL`             | `icthelpdesk@deoever.be`                      | Public support and task pane mail links                                                                                              |
| `AUTO_SIGNATURE_ENABLED`     | `true`                                        | Register automatic events for new mail, recipients and the From field                                                                |
| `SEND_VALIDATION_ENABLED`    | `true`                                        | Register and run the Smart Alerts send check                                                                                         |
| `SEND_VALIDATION_MODE`       | `PromptUser`                                  | Outlook send policy. Other supported values are `SoftBlock` and `Block`                                                              |
| `PROFILE_CACHE_DURATION`     | `300`                                         | Seconds of verified in-memory profile reuse per active runtime, 0 to 86400. Zero disables reuse.                                     |
| `SIGNATURE_TEMPLATE_VERSION` | `"1"`                                         | Text version in the signature marker and item stamp. Change when updating the template or formatting rules.                          |
| `MANIFEST_VERSION`           | `"1.0.0.0"`                                   | Four-part Outlook version. Increment on changes to URLs, commands, event registrations, send mode or manifest metadata.              |
| `CONTACT_LABELS`             | `{"F":"Francine","M":"Marianne","N":"Nikki"}` | Case-sensitive leading prefixes in the mobile field. Omit colons in the map. Use `{}` to disable expansion.                          |
| `BANNER_WIDTH_PT`            | `500`                                         | Original intended width in points, constrained to 100–800                                                                            |

An example change for a second accepted domain is `"INTERNAL_EMAIL_DOMAINS": ["deoever.be", "second.example"]`. Add a domain only if all of its recipients should receive internal signatures. Exact matching prevents a lookalike or subdomain from accidentally qualifying.

A release build validates the public identifiers, hosting origin, domain names, field types, mode, version, helpdesk address and allowed setting keys. Never put secrets, private phone lists, raw workflow exports or employee overrides in any build settings. The local override and dotenv files are conveniences. Every value used by the browser must be treated as public.

## Signature source and formatting choices

The source is the **Email handtekeningen Manueel** Power Automate definition provided by Vzw De Oever. The original export and its connection, group, organisation and flow identifiers are excluded from the repository. No distribution or group maintenance logic runs in the add-in.

| Source in the workflow                                  | Implementation choice                                                                                                  |
| ------------------------------------------------------- | ---------------------------------------------------------------------------------------------------------------------- |
| `Get_user_profile_(V2)`                                 | Graph v1.0 returns the selected fields of the current employee                                                         |
| `Leefgroep Body Helper` and `Condition_2`               | Preserve positional site, street, postal code, city and phone data                                                     |
| `Apply_to_each_1-copy`, `Condition_3` and `Condition_6` | Replace mutable counters and nested branches with deterministic rows, surplus mobiles and separately labelled contacts |
| `Send_an_email_(V2)-copy-copy_1`                        | Use the signature portion starting with the salutation. Exclude the employee instructions and distribution message.    |

The full version keeps the salutation, bold name, job title, contact rows, website, two social icons, partner line, registration, banner and Dutch disclaimer. [brand.ts](../src/domain/brand.ts) contains the public legal copy and link destinations. [signature.ts](../src/domain/signature.ts) contains the renderer. The original email describes a short internal version. This implementation ends it after the contact details. All normal mobiles have the `M:` label, landlines use `T:`. Employee mail and UPN are used for identity checks and are omitted from the visible template.

The flow uses colours `#004259` and `#0073a5`. Office documents that `setSignatureAsync` does not support inline CSS. The HTML renderer uses scoped internal CSS with presentational email attributes as fallbacks. Width is also supplied in pixels for clients that strip styles. All employee text and generated labels are escaped. Clients can vary fonts, line wrapping, remote-image display and dark mode. Plain text contains the same visible information with text links instead of images. Both representations must fit the documented 30,000-character limit.

### Location and telephone policy

1. Trim whitespace, preserve pipe positions, and suppress missing values and literal null-like sentinels. Join given name and surname, falling back to the display name. Refuse insertion without any usable name.
2. Use the office location slots as anchors. If absent, use the longest address column. Join equal-width columns by index. Print other address columns separately, grouped by their own widths. One address is never repeated across several workplaces.
3. Flatten normal Graph business phone arrays and pipe-delimited array entries in order. Keep explicit gaps. A short unpadded phone column is ambiguous, so print its numbers separately. A phone at an empty site is also separate. A complete prefix of slots maps in source order. Surplus numbers follow as separate rows. This assumes additional numbers come after the location slots. Use `|` placeholders for missing positions.
4. Only a leading recognised prefix such as `M:` in the source mobile field means a named contact. It consumes its position without shifting later numbers and prints separately as `Marianne:`. Unlabelled mobiles print with `M:`. Unknown leading labels retain their label and produce a warning. A prefix inside a number is never expanded.
5. Deduplicate using a comparison key that removes common punctuation and accounts for Belgian `+32`, `0032` and trunk prefixes. Preserve the chosen number's display formatting. A named contact takes priority, then an explicitly labelled contact, then a landline. A repeated ordinary number associated with different sites is printed once outside the sites.
6. Inconsistent widths and incomplete, unassigned, unknown or conflicting details generate Dutch warnings in the task pane. They do not prevent insertion. An ambiguous directory value cannot be resolved by guessing. Correct the data in the directory and refresh.

## Runtime behaviour

The XML manifest has a Mailbox 1.10 compose command and a nested 1.1 override. The default automatic feature set requires Mailbox 1.13 for From changes. Send-only requires 1.12. On clients that cannot use the event override, the ribbon command can remain available where the underlying APIs are supported. NAA is a runtime capability check, not a manifest requirement. No mobile form factor is advertised.

- `OnNewMessageCompose` covers new mail, replies and forwards. Outlook does not fire it merely because an existing draft is reopened. The pane can still insert a signature.
- `OnMessageRecipientsChanged` reevaluates To, Cc and Bcc. All recipients must have accepted domains. Empty, outside, distribution-list and unresolved addresses select the full version. The add-in does not expand groups. A same-version, same-audience, same-format session stamp avoids unnecessary rewrites on subsequent recipient changes.
- `OnMessageFromChanged` reevaluates the sending mailbox. Different From addresses, including aliases that cannot be verified, are skipped. Switching to a shared mailbox can leave a previously inserted signature in the draft. The add-in warns on a detected switch from a signed message and leaves the shared signature untouched. Check it before sending.
- `OnMessageSend` reads the current body locally, asks Outlook for the host's current-message representation when available and checks the expected version and visible details. It never writes the body or silently repairs mail. Shared senders bypass this check.
- The task pane lets the employee preview and manually select a version. Automatic mode follows the recipient list. A manual selection conflicting with policy can trigger a warning at send time. Sender and recipients are read again before insertion.

The validator parses HTML as inert data, ignores style and script content, and recognises common Outlook and other quoted-message containers plus common reply headers. It checks visible employee details once, the correct footer, and a version marker when retained. It tolerates benign HTML rewrites. A session stamp or hidden marker alone is insufficient. This is a practical editing check. Unusual replies, translations, manually pasted content and client rewrites can cause false warnings or missed changes. It cannot authenticate legal content, verify a remote image was loaded, or enforce transport compliance.

`PromptUser` permits correction or sending anyway. `SoftBlock` requires fixing a reported problem when the add-in runs, but allows sending when it is unavailable. `Block` can prevent sending even when the add-in is unavailable. Keep `PromptUser` during rollout. An event cannot interactively resolve an authentication challenge. On a client without NAA the pane may still insert manually, but background validation cannot establish a trusted profile. A stricter policy can prevent those employees from sending. Test all clients and failure cases before changing the mode.

The only signature write is `body.setSignatureAsync`. It targets the current item and replaces a recognised signature. No full-body rewrite, undocumented roaming API, permanent default signature change, send, group update or mailbox history lookup is performed. Event registration runs immediately, independent of `Office.onReady`. The classic-compatible IIFE has no external chunks. Office supplies the host and authentication bridge. Code paths in JavaScript-only events do not need a DOM, a dialog, interactive sign-in, persistent browser storage or a URL constructor. Each handler completes once, including on errors or watchdog expiry.

## Data boundaries

**Microsoft Graph** receives a delegated request for the signed-in employee only.

```http
GET https://graph.microsoft.com/v1.0/me?$select=id,displayName,givenName,surname,jobTitle,mail,userPrincipalName,businessPhones,mobilePhone,officeLocation,streetAddress,postalCode,city
```

**Outlook** grants `ReadWriteItem`, the manifest permission needed to insert the signature in the current draft. It is separate from Graph `User.Read`. The application reads sender and recipient metadata for policy decisions. Only send validation reads the current message body. Body content and recipient lists stay in the Outlook runtime. A session stamp contains only template version, audience and format. No addresses, employee IDs or tokens are stored in that stamp.

**Entra and MSAL** handle sign-in. The application uses a tenant-specific authority and checks the returned tenant, object ID, Graph ID and mailbox identity against primary SMTP, Graph mail or UPN. It checks From again before writing. Unverifiable identities do not get a personal signature. Shared mailbox membership and other employees' phone numbers are outside scope.

The broker tries silent acquisition first. Expired grants, 401 and 403 responses get a bounded silent renewal. Supported Graph claims challenges are passed to MSAL using the configured authority. A challenge is held in memory for up to five minutes for a user-initiated retry. Only the employee's **Aanmelden** action can initiate interactive sign-in. Cancellation, tenant mismatch, throttling and policy errors use fixed messages. No raw exceptions, claims, access tokens or employee details are logged.

On clients without a supported broker, only the task pane can use the fallback. It requires the Office Dialog API, DialogOrigin 1.1 and secure browser cryptography. Standard MSAL first tries silent SPA sign-in using `redirect.html`. On user action, a top-level Office dialog at `auth.html` runs the Entra authorization-code flow with PKCE. The dialog validates identity, calls Graph, clears the MSAL cache on success and returns a projected profile to the exact parent origin. The pane checks origin, a random single-request nonce, tenant and mailbox. A token never crosses that channel. MSAL manages session storage inside the redirect dialog. Other caches are memory-only. No application code persists tokens. Unsupported clients show guidance. The fallback is never an alternative to an enforced organisational policy.

The profile cache lives in the current runtime only. Silent sign-in still checks account identity before NAA cache reuse. Background event processes may end after each activation. A separate pane or event may need another Graph call. The open preview holds the last loaded data until replaced or closed. A failure to reach Graph does not activate an offline signature source.

**GitHub Pages** serves static web content with no employee-specific URLs. The public page uses fictional data. Mail images are ordinary static PNG references that can be blocked or proxied by clients. Like any image request, loading them can expose ordinary network metadata to the host. There are no tracking parameters, analytics scripts, external tracking pixels or application-owned telemetry. Microsoft services and GitHub operate under their own service policies.

### Artwork and dependencies

The [banner](https://www.deoever.be/wp-content/uploads/2024/09/banner-algemeen.png), [LinkedIn](https://imgmsgen.com/img/bookmark/ln.png) and [Instagram](https://imgmsgen.com/img/bookmark/it.png) graphics correspond to the existing template. The add-in icons are resized from [De Oever's site icon](https://www.deoever.be/wp-content/uploads/2022/10/cropped-fav-270x270.jpg). All are bundled locally to avoid third-party image calls from the template. The names and artwork remain subject to the organisation's and respective owners' rights. Check the right to redistribute before reuse outside this deployment. The build copies Montserrat and dependency licences into the static output, with notices at `licenses.txt`.

## Microsoft implementation references

- [Read the signed-in user and permissions](https://learn.microsoft.com/en-us/graph/api/user-get?view=graph-rest-1.0) and [Outlook add-in permissions](https://learn.microsoft.com/en-us/office/dev/add-ins/outlook/understanding-outlook-add-in-permissions)
- [NAA requirements](https://learn.microsoft.com/en-us/javascript/api/requirement-sets/common/nested-app-auth-requirement-sets), [Microsoft's event NAA sample](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/auth/Outlook-Event-SSO-NAA) and [claims challenges](https://learn.microsoft.com/en-us/entra/identity-platform/claims-challenge)
- [Office dialog authentication](https://learn.microsoft.com/en-us/office/dev/add-ins/develop/auth-with-office-dialog-api) and [MSAL v5 redirect bridge](https://learn.microsoft.com/en-us/entra/msal/javascript/browser/redirect-bridge)
- [Event activation](https://learn.microsoft.com/en-us/office/dev/add-ins/develop/event-based-activation), [runtimes](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/runtimes) and [From changes](https://learn.microsoft.com/en-us/office/dev/add-ins/outlook/onmessagefromchanged-onappointmentfromchanged-events)
- [Body and setSignatureAsync](https://learn.microsoft.com/en-us/javascript/api/outlook/office.body?view=outlook-js-1.15), [Smart Alerts and send modes](https://learn.microsoft.com/en-us/office/dev/add-ins/outlook/onmessagesend-onappointmentsend-events)
