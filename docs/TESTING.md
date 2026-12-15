# Verification, pilot and maintenance

## Repeatable checks

Run in a clean source checkout with Node 24 LTS. The application has no running server dependency. Development tools and the test browser run on the administrator's machine or a GitHub runner.

```powershell
npm.cmd ci --ignore-scripts
npm.cmd run check
npm.cmd run test:browser
npm.cmd audit
```

`npm run check` performs TypeScript, ESLint, Prettier, Vitest, a development bundle and a production-style example. Vitest builds its own release fixture, executes the IIFE without browser storage or a DOM and simulates Office callbacks and the MSAL broker. Tests cover alignment, duplicate numbers, label rules, safe HTML, disclaimer fidelity, recipient changes, shared senders, errors, quoted replies, send validation, authentication and configuration. Test sites remain under ignored `build/`, isolated from deployable output.

The browser suite uses Playwright Core with installed Chrome or Chromium. Set `$env:CHROME_BIN` to the browser executable if necessary. It intercepts all requests and exercises the built task pane and support pages at multiple widths, including dark mode, plus the actual MSAL browser controller with a simulated authorization code, PKCE verifier and Graph response. Inspect `build/screens/` for the screenshots. No live mailbox is used. A real Microsoft 365 pilot is still required.

After providing the public settings, run the following for the current project.

```powershell
npm.cmd run build:release
npm.cmd run verify:site -- https://b1ts-admin.github.io/Outlook-Signature-De-Oever/ --project
```

A root deployment uses the root URL and omits `--project`. The verifier checks the deployed files byte for byte, response status, key MIME types and the event allowlist. It rejects redirects, GitHub Pages error pages and stale responses. Use the same settings, revision and lockfile as the deployed artifact. For a setup-pending site use `npm.cmd run build` with only the real `PUBLIC_BASE_URL` set and both Entra placeholders intact.

The build checks XML well-formedness and event packaging. For independent Office schema validation, run Microsoft's validator against the generated file. This optional command downloads the Microsoft CLI and sends the public XML to Microsoft's validation service.

```powershell
npx.cmd --yes office-addin-manifest@3.0.1 validate dist/manifest.xml
```

A valid XML document does not establish that the tenant consent, redirect origins, live broker, network or deployment assignment works. See [manifest validation guidance](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/troubleshoot-manifest).

## Pilot acceptance

Run each applicable scenario in **new Outlook for Windows** and **Outlook on the web** with a controlled pilot mailbox. Use only approved recipients for send tests. Keep screenshots, message content and real directory data out of public issues and commits.

| Scenario                                                                | Expected behaviour                                                                                                                                                                              |
| ----------------------------------------------------------------------- | ----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| App assignment and first open                                           | **Handtekeningen** is available while composing. Eligible accounts authenticate silently when possible. No sign-in dialog interrupts a background event.                                        |
| Conditional Access, MFA or consent required                             | The employee can choose **Aanmelden** in the pane. Cancelling leaves the draft unchanged and offers another attempt. The policy must be satisfied before use.                                   |
| Wrong tenant, wrong employee or no verified From                        | Personal insertion is refused. No raw error, claim or token is shown.                                                                                                                           |
| New email with no addresses                                             | The full signature appears. Existing draft text remains.                                                                                                                                        |
| To field contains only employees                                        | The short signature has the employee details without the external footer.                                                                                                                       |
| External Cc or Bcc, empty recipients or a list                          | The full signature returns. Remove the external recipients and confirm the short version returns once.                                                                                          |
| Reply and forward                                                       | The signature is in the new portion. Quoted signatures are ignored by the normal send check.                                                                                                    |
| Existing draft or conflicting default signature                         | Inspect and use manual insertion if necessary. Check both new and reply Outlook defaults if duplicates remain.                                                                                  |
| Inconsistent pipe fields                                                | The pane reports generic, non-blocking warnings. Check that no number moved across an empty slot and no address was guessed.                                                                    |
| Named contacts                                                          | Confirm that leading F, M and N labels expand once and an ordinary mobile still prints with M.                                                                                                  |
| Directory correction                                                    | Change a permitted test attribute, wait for Graph propagation, choose **Vernieuwen** and verify new details.                                                                                    |
| Shared From selected                                                    | No personal signature is created for the shared mailbox. After a switch, check for a leftover personal signature and any notice before sending.                                                 |
| HTML and plain text                                                     | Check the delivered layout, address rows, banner, social links and disclaimer. Test a recipient with remote images disabled. A plain-text message has readable links without markup.            |
| Valid send                                                              | Sending proceeds without a draft rewrite.                                                                                                                                                       |
| Delete the signature, change a contact or leave only a quoted signature | The default Smart Alert offers correction or an override. Restore the automatic version in the pane and retest.                                                                                 |
| Slow host, expired session, offline or throttled Graph                  | The operation stops or prompts safely. No unhandled raw personal data appears. Verify the effect of the configured send mode.                                                                   |
| Client without NAA                                                      | When supported, a user-initiated Office dialog can retrieve a profile for manual insertion. Background validation may warn. Otherwise the pane explains how to open a supported Outlook client. |
| Assignment restricted                                                   | An assigned group member succeeds. A user outside the group cannot obtain a profile through this enterprise application.                                                                        |

## Diagnosis

| Symptom                             | Check                                                                                                                                                                                                                                 |
| ----------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Setup message persists              | Confirm both repository variables exist with the correct names and that a fresh workflow completed on the expected commit. Check the hosted site, then reopen Outlook after caches expire.                                            |
| Redirect URI error                  | Check the SPA platform, exact hostname, port, path capitalisation and page name. The broker URI has no path or trailing slash. Check for an outdated manifest.                                                                        |
| Repeated sign-in prompt             | Check the tenant GUID, enterprise application assignment, delegated consent, Conditional Access and sign-in logs in the secure Entra portal. Do not copy tokens or raw claims into a ticket.                                          |
| Task pane absent                    | Confirm Integrated apps assignment, Exchange Online mailbox, compose surface, propagation time and client requirement sets.                                                                                                           |
| Pane works but events are missing   | Check admin deployment, manifest overrides, event switches, NAA support and the availability of `runtime.html` and `events.js`. A separate command-only client may support manual insertion.                                          |
| Unexpected short or full version    | Inspect all three recipient fields and exact configured domains. A list is treated as external. Unresolved recipients may change after Outlook resolves them.                                                                         |
| Stale or missing artwork            | Check public asset URLs, remote image policy and the deployed public base. An image proxy may cache the old artwork.                                                                                                                  |
| Deployment failed                   | Inspect the first failed Actions job. Check Pages source, workflow permissions, branch rules and variable pairing. A verification failure after publication may indicate CDN propagation. Compare with a fresh build before retrying. |
| Root allowlist returns an HTML page | Ensure the site owns the origin root, hidden files were uploaded, and `.nojekyll` and `.well-known/` exist in the artifact. A project site only covers its own path.                                                                  |

## Change control and rollback

1. Keep changes to formatting, rules and public settings under review. Bump `SIGNATURE_TEMPLATE_VERSION` when signatures change. Bump `MANIFEST_VERSION` when XML behaviour, URLs or metadata change.
2. Run the tests and compare the example and generated XML. Changes to static scripts or assets at existing URLs take effect after web caches refresh. Re-upload changed manifest XML as an update to the existing add-in in Microsoft 365.
3. For an incident, pause or remove assignment in Integrated apps if necessary. For a configuration rollback, restore the previous public repository variables separately. For a source rollback, revert the affected change on `main` and let the checked pipeline republish. Keep the same add-in ID. Use a higher manifest version when redistributing previous manifest behaviour.
4. To suspend automatic insertion or validation selectively, set its flag to `false`, rebuild and update the manifest. Runtime guards also respect the flags while the old manifest propagates. Strict send modes may still block if the service is unreachable, so maintain an admin recovery path.
5. Verify the public artifact and repeat the pilot before expanding again. This project has no application telemetry. Support should collect the client version, approximate timestamp, affected operation and fixed error text only.
