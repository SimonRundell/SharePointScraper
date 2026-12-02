# SharePoint Scraper - Progress Notes

## Resuming in a new session

Read this whole file before doing anything else, and read `Services/SharePointClient.cs` and `MainForm.cs` to see the actual current code (this file describes it but the code is the source of truth). Do not re-propose hypotheses already marked **falsified** below without new evidence - several plausible-sounding theories have already been tested and ruled out, and re-running the same reasoning wastes a session. The project is not in git, so there is no commit history to lean on - this file is the only record of what's been tried.

The user runs the app themselves (`dotnet run` from `SharePointScraper/`) and pastes log output back - the assistant cannot run the GUI app directly (sandboxed environment blocks it). Never ask the user to paste raw cookie values; the app only ever logs cookie *names*, and that's deliberate (see the security note in `GetWithThrottleAsync`) - don't change that.

## Goal

Teacher tool to list student assignment files on a college SharePoint site (Working Files -> Student -> Assignment -> file) along with last-modified times. Phase 2 (not started) will poll periodically to track when students are actively working. Everything must be heavily throttled: the user was previously suspended by IT for an automated tool that hit SharePoint too fast.

No IT/Azure AD app registration is available, so this cannot use Microsoft Graph with a proper app registration. Instead it piggybacks on the user's own interactive browser session.

## Architecture

- .NET 8 WinForms app (`SharePointScraper/SharePointScraper.csproj`), self-contained target `win-x64`.
- `WebView2` control handles sign-in only (normal Microsoft 365 SSO/MFA flow, authentic Edge user agent).
- After sign-in, the app reads cookies out of `CoreWebView2.CookieManager` and uses them on a plain `HttpClient` to call the classic SharePoint REST API (`_api/web/...`), not Graph. This needs no app registration, authenticates on the session cookie, and is the same mechanism Office/OneDrive/SharePoint's own UI use.
- All REST calls are made serially (no concurrency), with a deliberate delay + jitter between every call, and backoff on 429/503. See `Services/SharePointClient.cs`.
- `Config/AppConfig.cs` reads/writes `.config.json` next to the executable (site URL, root folder path, throttle delay/jitter, max retries).

## Site structure (confirmed)

```
/sites/U2FTUCO06A/Student Work/Working Files/      <- real folder, ItemCount 19
  <STUDENT NAME>/                                   <- 19 real subfolders, ItemCount ~20-24 each
    <assignment folder>/
      <file>.docx
```

Confirmed via the "Diagnose root" button, which dumps raw JSON for a folder's own properties plus its `/Folders` and `/Files` collections.

## Debugging timeline

1. **First attempt**: `Start scan` returned 0 folders. Root folder path resolved fine (200 OK), but `/Folders` came back as an empty array.
2. Used the sharing-link URL the user grabbed from the SharePoint UI to confirm the real server-relative path (`/sites/U2FTUCO06A/Student Work/Working files` - lowercase "files"). Case turned out not to matter, SharePoint resolves it either way.
3. Added a **Diagnose root** button that dumps the folder's own properties (`ItemCount`), its `/Folders`, and its `/Files`, each with an explicit `$select=...`. This worked immediately and reliably every time it was tried, returning all 19 student folders with correct names and item counts.
4. Hypothesis 1: the production `/Folders` and `/Files` calls were missing `$select` while Diagnose had it. Added `$select` to the production queries. **Did not fix it** - `Start scan` still returned 0 folders, Diagnose still worked.
5. Hypothesis 2: session cookie needs time to settle right after sign-in. Added a retry loop with increasing backoff (2s, then widened to 3/5/10/15/20s, ~59s total). **Did not fix it** - all 6 attempts in the loop still returned empty, while a Diagnose click a couple of minutes later still succeeded.
6. Hypothesis 3: the cookie snapshot was captured once per crawl and reused across retries, so if the initial snapshot was bad, retrying with the same stale snapshot could never help. Refactored `SharePointClient` to take a `Func<Task<string>> getCookieHeader` and re-fetch cookies from WebView2's live cookie jar fresh before every single request, not just once at the start. **Did not fix it** - identical result: 6 fresh-cookie attempts over ~59s, all empty.
7. Hypothesis 3b (burst pattern): removed the auto-retry loop entirely, single attempt only, on the theory that SharePoint's edge/WAF was silently degrading responses to bursty-looking sessions. **Falsified directly**: a single isolated `Start scan` click (no burst, no retries, several minutes after a successful Diagnose) still came back empty, while a `Diagnose root` click moments earlier - which itself fires *three* requests back to back - succeeded. Burst pattern cannot be the cause: fewer requests failed, more requests succeeded.
8. At this point the two code paths were re-checked line by line and found to build byte-for-byte identical URLs, identical cookie-fetch logic, identical throttling. With client-side causes exhausted, the working explanation became server-side: SharePoint Online's front-end farm has no guaranteed session affinity, and a node that hasn't resolved this account's permissions yet might respond 200-with-empty instead of erroring. Added a bounded single retry on empty results (`GetListWithEmptyRetryAsync` in `SharePointClient.cs`: wait 4s, try once more, accept whatever comes back) on the theory that this explained the inconsistency.
9. **Hypothesis 8 falsified by the user pointing out the obvious flaw**: random per-node inconsistency would produce *some* successes from Start Scan and *some* failures from Diagnose, eventually, across many trials. It hasn't - across every single test run so far (many hours, multiple app restarts, varied timing, varied burst/no-burst), **`Start scan`'s root-folder call has never once succeeded, and `Diagnose root` has never once failed.** That is a deterministic correlation with which button was clicked, not a probabilistic one. Re-read `MainForm.cs` and `SharePointClient.cs` side by side line by line specifically looking for this; found none - both button handlers build the request through the exact same `GetWithThrottleAsync` method, confirmed by direct character-for-character comparison of the actual logged URLs from both a failing and a succeeding call in the same test round. No difference found yet.

## Current state

Since no further difference could be found by reading the code, added real observability instead of another guess: `GetWithThrottleAsync` now logs, for every request, the **names** of the cookies being sent (never values - these are live session credentials and the log gets pasted into chat, so logging values would leak them) and selected diagnostic response headers from SharePoint (`SPRequestGuid`, `X-SharePointHealthScore`, `Cache-Control`, `Age`, `X-MSEdge-Ref`). This has not yet been run - the instrumentation was added and built successfully but no test has been done with it.

## Open question / next test

In one session, click **Diagnose root**, then click **Start scan**, and capture both logs in full. Compare the cookie names and response headers line by line between a request that's expected to succeed and one expected to fail. Look specifically for:
- Any difference in which cookies are present (not values, just names/count) between the two calls.
- Any difference in the diagnostic headers SharePoint returns (cache hit indicators, differing request GUIDs that might hint at routing, health score).

If the headers and cookie names are identical and yet one still fails: the remaining explanation is something outside what this app can observe from the client side (e.g. something specific to how SharePoint treats this particular request pattern that doesn't show up in headers), and it may be worth trying a structurally different request from the "Start scan" code path - e.g., have `CrawlAsync`'s very first call be a copy of Diagnose's exact 3-call sequence (folder-properties, then Folders, then Files) rather than jumping straight to `/Folders`, to see if having an earlier "warm-up" call changes the outcome for the calls after it. This hasn't been tried yet and would be a reasonable next experiment if the header comparison comes back clean.

Also still open from before: Diagnose has only ever listed the Folders/Files of the *root*; a full crawl descending into real student/assignment folders has never yet successfully completed, so it's unconfirmed whether the same empty-result issue happens one level down too.

## Files

- `SharePointScraper/MainForm.cs` - UI: sign-in tab (WebView2), results tab (grid + log), Start scan / Diagnose root / Export CSV buttons.
- `SharePointScraper/Services/SharePointClient.cs` - throttled REST crawler.
- `SharePointScraper/Config/AppConfig.cs` - `.config.json` loader/saver.
- `SharePointScraper/Models/SpFileRecord.cs` - one row of output (student, assignment, filename, last modified, size).
