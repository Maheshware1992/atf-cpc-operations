# Validation record

- Component-master regression suite passed, including full daily script syntax and new-site selection/tool persistence checks.
- 67 backend assertions passed: real RSA signatures; forged token rejection; wrong tenant/audience/issuer/algorithm/nonce/role; token time bounds; one-time login nonce; Owner/Manager restrictions; opening import; revision conflicts; duplicate/retried requests; master additions/updates/inactivation/reactivation; append failure recovery; session expiry/logout; existing logging function preservation; sheet-cell-safe chunk storage.
- Package production dependency audit: zero reported vulnerabilities at preparation time.
- `git diff --check` passed.
- Chromium browser tests are supplied, but the host Chromium wrapper points to a missing executable; automatic browser download was denied (HTTP 403). Do not count that suite as passing. 16 DOM checks passed using jsdom and a mocked Microsoft client: shared selectors, blocked local edits, unfinished-draft protection, offline cache warning, role-specific screens, reviewed save and identical retry. These do not verify browser rendering or real Microsoft sign-in.
- No production spreadsheet, existing Google Apps Script deployment, Microsoft permissions or real operating entries were modified by these automated tests.
- Microsoft popup login, actual Apps Script execution, browser CORS response handling, two real devices and phone rendering remain live acceptance requirements.
