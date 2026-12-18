# CPC Manager and Owner update

This update adds a separate Microsoft sign-in page at `management.html`, a dedicated `auth-callback.html`, shared operating masters and an Owner review of entries already received by the existing spreadsheet. Daily operators continue using `index.html`.

## What is and is not active

GitHub deployment publishes only the frontend. New management endpoints require a manual update in the spreadsheet-bound Apps Script project. Until the backend is installed AND Mahesh publishes opening masters, existing daily operation uses existing browser settings. Never claim Microsoft permissions are enforced by the previous four-digit PIN screens.

The new management backend checks Microsoft RS256 signatures, signing-key issuer, tenant, application audience, version, expiry/not-before/issued-at, one-time server nonce, stable user object ID and the assigned CPC app role. It issues a separate 15-minute maximum management session. Roles are refreshed on the next Microsoft sign-in; revocation can take up to the management session lifetime. A cached master is read-only operating data, never authority to write.

The original daily read/write endpoints remain anonymous for compatibility in this phase. Supervisor names remain selected names, not verified employee identities. This update does not provide plant-by-plant authentication for daily entries or close the old public data endpoints. Supervisors cannot write the new shared master backend without Manager/Owner credentials. Old browser PINs do not confer cloud write access. Owner review is based on received spreadsheet records, not proof that every queued submission arrived.

## Configured Microsoft registration

- Tenant: `8651b3e3-4275-415f-a969-88122ef953e6`
- Client: `c65afc10-4526-4458-88e2-5b932b2c6537`
- Single organisation only.
- SPA redirect: `https://maheshware1992.github.io/atf-cpc-operations/auth-callback.html`
- App roles: `CPC.Owner` for Mahesh and `CPC.Manager` for Prashant.
- Only `openid profile` are requested. No mail or file permissions, implicit grant, client secret or Graph access is required.

## Install backend — Mahesh

1. Make a backup copy of the CPC Google spreadsheet. Save the existing Apps Script source separately. Retain the current deployment ID/URL.
2. Open the spreadsheet → Extensions → Apps Script.
3. Use **one installation route only**. Recommended: open `apps-script/CPC_Management_Install.txt`, copy its entire contents, and replace the existing `Code.gs`. This includes the legacy logging functions, management code and pinned verification bundle. Do not add the component `.gs` source files as well, which would duplicate handlers/globals.
4. Save. Choose `setupCpcManagement` in the Run dropdown and run it from the editor. Review Google's authorisation prompt yourself. It adds only `CPC_Master_Versions` and `CPC_Master_Audit`, and records the existing spreadsheet ID in Script Properties. Repeating setup does not erase data.
5. Deploy → Manage deployments → edit the EXISTING web app deployment → select New version → Deploy. Keep its previous execute-as and access settings so existing phones still submit to the same `/exec` URL. The management methods enforce their own verified Microsoft role checks; they do not trust the public deployment setting.
6. Open `management.html` in the same browser where Highway Roop and other custom masters were added. The Apps Script URL should prefill from that browser's current settings. Otherwise paste the same existing `/exec` URL; do not use `/dev`.
7. Check connection. If this reports a missing backend/update/identity configuration, stop before importing anything and inspect the deployed version.
8. Sign in with Mahesh's company Microsoft account. First sign-in may require provider/admin consent depending on tenant policy. Do not add mailbox or file permissions to work around a consent prompt.

## Owner opening import

1. In Daily operations → Settings → Mahesh, select **Export this browser's masters**. It exports the same locally visible site/machine definitions, merged default and saved tools, and supervisor names. It excludes logs, PINs, prices, URLs, queues and unique-tool movement history.
2. If other phones contain additional locally added masters, collect and reconcile them before publication. The current app never synchronised these automatically. An incomplete opening file can hide unimported plants from shared selectors.
3. In Management, select the exported JSON. Review every site and component and the tool count. Confirm and publish only once the opening set is complete.
4. Import is Owner-only and one-time. A Manager cannot replace the opening snapshot or grant account roles. After publication use explicit add/update/activate/deactivate actions; there is no master/history delete action.
5. On a supervisor's phone, finish any in-progress entry, reload the app, and use **Refresh shared masters**. Verify Highway Roop → Connection Block → its actual machine and tool before real use. Do not clear browser data or unsynced queues.

## Manager workflow

Prashant opens `management.html` and signs in with Microsoft. He can add plants with their first component, add components/machines, add supervisors, add tools, update tool metadata/standard life, and activate/deactivate existing records. Every save is explicitly reviewed and confirmed. A concurrent revision change rejects the stale save. If a network result is uncertain, use **Retry the same save**; its request ID is preserved across page reload in the current browser tab session. Sign-in expiration requires signing in again.

A component name still identifies one tool list shared across all plants using that name, matching the existing app model. Use distinct component names for different applications with different tool lists. Machine identifiers cannot be renamed through this update; add a corrected machine and deactivate the old one. Standard-life updates affect future selectors; past operating rows retain submitted values.

Shared masters refresh on application load, when a Sheets URL is saved, or by explicit refresh. They are not pushed live into an unfinished form. Offline devices retain the last downloaded revision and show a refresh failure message; they may have stale choices. Old local master definitions are retained separately for recovery; do not edit JSON/browser caches to override the central register.

## Owner review

Mahesh can inspect plant shift-row counts, latest entries in a selected range, reported machine/component quantities/rejection, tool changes with achieved/standard life, and the last 100 master-change audit events. Maximum range: 31 days. No cross-stage finished-part total is calculated. Legacy duplicate shift rows remain visible and are not silently removed. "No entries" is not labelled a missed shift without an agreed shift schedule. This is not yet the final monthly dispatch-based CPC/profitability dashboard.

## Acceptance checks before handover

- Mahesh signs in and is identified as `CPC.Owner`; Prashant as `CPC.Manager`.
- An employee without either role cannot enter Management even if a browser panel is manually revealed.
- Owner imports the reviewed opening master file once; Prashant is denied the opening-import API.
- Prashant adds one agreed real plant/component/machine/tool, then confirms it appears on a second supervisor device after refresh/reload. Do not add test masters to the real shared register unnecessarily.
- Two sessions editing from the same revision: the second save must reject until refreshed.
- Deactivating a tool removes it from new choices but preserves its master/audit history and past entries.
- A real daily entry submitted through the unchanged daily flow reaches the intended existing Google spreadsheet and appears in Owner review. The old no-CORS queue receipt limitation is not fixed by this update.
- Check Owner review and master forms on a phone.

## Rollback

Keep the pre-update Apps Script source and Git commit. Restore/redeploy that source if the backend fails. Restore the previous frontend commit if necessary. Keep new master history tabs; do not restore an old spreadsheet over newly collected entries. Cached shared masters on phones do not automatically roll back when a server is reverted; remove ONLY `atf_cpc_shared_master` after exporting/backing up device setup, or publish a corrected revision. Never clear all site data/queues as a rollback shortcut.

## Development

`npm ci --ignore-scripts` → `npm run build:manager` → `npm test`.

The verification bundle uses node-forge 1.4.5 (MIT); the browser auth and redirect bridge use Microsoft MSAL Browser 5.32.0 (MIT), pinned in package-lock. The verification bundle is built for Apps Script without browser-only global requirements. Do not edit generated bundles; rebuild from `management/` sources. License copies are included.

The Apps Script tests use in-memory Sheets/Cache/Lock mocks and real Node-generated RSA signatures; they do not run against Google's servers. Microsoft sign-in and live Apps Script/CORS acceptance still require the manual checks above. Full browser testing availability is recorded in VALIDATION_MANAGER.md.
