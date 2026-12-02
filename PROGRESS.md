# SharePoint Scraper - Progress Notes

## Resuming in a new session

Read this whole file before doing anything else, and read the actual current code in `SharePointScraper/` to see what's really there - this file describes it but the code is the source of truth. The project is now a git repo with a GitHub remote (`https://github.com/SimonRundell/SharePointScraper.git`) - check `git log` for what's actually landed, rather than assuming this file is perfectly current.

The user runs the app themselves (`dotnet run` from `SharePointScraper/`) and pastes log/screenshot output back - the assistant cannot run the GUI app directly (sandboxed environment blocks it). Never ask the user to paste raw cookie values; the app logs cookie *names* only to a local file under `log/`, never to chat - don't change that.

**The empty-results bug from earlier (see timeline below) is RESOLVED.** Root cause found and fixed at a work-machine session not directly witnessed by this assistant - see step 10.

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
9. **Hypothesis 8 falsified by the user pointing out the obvious flaw**: random per-node inconsistency would produce *some* successes from Start Scan and *some* failures from Diagnose, eventually, across many trials. It hadn't - every single `Start scan` attempt failed, every single `Diagnose root` attempt succeeded, a deterministic correlation with which button was clicked, not a probabilistic one. Re-read `MainForm.cs` and `SharePointClient.cs` side by side specifically looking for a difference; found none by inspection - both paths built byte-for-byte identical requests via the same `GetWithThrottleAsync` method.
10. **Actual root cause, found at work**: a plain JSON case-sensitivity bug. SharePoint's REST response wraps results as lowercase `{"value":[...]}`. The C# class deserializing it (`ODataList<T>`) had a PascalCase `Value` property with no `[JsonPropertyName("value")]` attribute and no case-insensitive deserializer option. `System.Text.Json.Deserialize` is case-sensitive by default, so `"value"` never bound to `Value` - it silently stayed at its empty-list default, no exception thrown. **This is why every theory about cookies, timing, bursts, and node affinity went nowhere**: `DiagnoseFolderAsync` never deserialized the response at all, it only ever printed the raw JSON string - so it structurally could not have been affected by a deserialization bug, no matter how many times it was run or how its results were compared against Start Scan's. Every "identical request, different result" observation was real and correctly diagnosed as "identical" - the divergence was entirely downstream, in parsing, a step Diagnose never performed. Fixed with `[JsonPropertyName("value")]` on `ODataList<T>.Value` (see `SharePointClient.cs`).

**Lesson for future debugging in this project**: when two code paths send provably identical requests but produce different outcomes, check what happens to the response *after* it comes back, not just the request. A raw-dump diagnostic tool (like `DiagnoseFolderAsync`) is good for confirming the server behaves consistently, but it will never catch a bug in your own parsing of that response, precisely because it bypasses that parsing.

## Current state - Phase 1 complete, Phase 2 substantially built

The project was restructured at work (commit history not available - arrived as a single "Initial commit" on the GitHub remote, merged into this local repo). Current architecture:

- **Multi-class support**: `AppConfig` now holds a list of class site names (`ClassNames`) and a tenant root URL, with a `SettingsForm` dialog to add/remove classes, pick which of two known folder structures a site uses (`Student Work/Working Files` or `Student Work/Submitted Files`), and set throttle delay/jitter. `BaseSiteUrl` and `RootFolderServerRelativeUrl` are now computed properties built from the selected class, not stored directly.
- **Auto sign-in detection**: `MainForm.PollForSignInAsync` polls once a second for up to 2 minutes after "Go to site" is clicked, watching for the WebView2 page to land on the target host with a `FedAuth` cookie present, then starts the scan automatically - no separate "Start scan" button anymore.
- **Fast per-student crawl**: `SharePointClient.GetStudentTreeAsync` pulls a student's whole assignment/file tree in one request via nested `$expand` (`Folders,Folders/Files`), instead of one `/Folders` call plus one `/Files` call per assignment folder - cuts a ~400-request crawl down to roughly one request per student.
- **Each student's latest file only**: results are grouped per student down to just their most recently modified file, not every file - the actual point being watching current activity, not archiving everything.
- **Phase 2 (periodic monitoring) is implemented**: `RescanPeriodicallyAsync` re-runs the crawl every `MonitorIntervalMinutes` (default 5) and reconciles the grid in place - new students get added, changed latest-files get updated and logged (`CHANGE: ...`), nothing is wiped and rebuilt each time.
- **Live document viewing**: selecting a grid row opens that student's latest file live in its Office Online editor in a reused secondary window (`DocumentViewerForm`), sharing the signed-in session automatically - this is the actual "see what they're typing" feature, achieved by opening the real live editor rather than polling content.
- **File-based logging**: the on-screen log textbox is gone. Every run writes a full timestamped log (`log/run_yyyyMMdd_HHmmss.log`) with every request, cookie names (never values), diagnostic headers, and raw response bodies - read the file directly rather than relying on the user to paste screen contents.
- **Housekeeping**: `README.md` and `LICENSE` added (CC BY-NC-SA 4.0, precis + link per the user's standing licensing preference, not full legal text), an app icon, a publish profile for self-contained `win-x64` output.

## Phase 3 - UI refinements

Requested and completed as a batch of small, independent fixes:

1. **Auto-opening the first student's document on load (bug)**: `DataGridView.SelectionChanged` fires automatically the moment the grid gets focus if it has rows but no `CurrentCell` set - this happens when `_tabs.SelectedTab = _tabResults` hands the grid focus right after a scan populates it, auto-selecting cell (0,0) and triggering the viewer. Fixed by keeping a `_suppressSelectionHandling` flag set for the *entire* scan, including the tab switch and an explicit `_grid.ClearSelection(); _grid.CurrentCell = null;` done *after* that switch - not just around the population loop, which was the first (insufficient) attempt. Opening a document now only happens on a genuine user click.
2. **Grid columns**: `ServerRelativeUrl` hidden (`Visible = false`, kept internally - `RescanPeriodicallyAsync` still uses it for change detection); a new `SecondsSinceModified` computed property added to `SpFileRecord` (not stored, calculated from `LastModifiedUtc` whenever the grid reads the row); headers explicitly set to "Last Modified" and "Size (Bytes)"; column order controlled by property declaration order in `SpFileRecord.cs` (Seconds Since Modified sits before Size (Bytes) per a follow-up swap request).
3. **Dynamic button text**: "Go to site" renamed to "Load {SelectedClassName}", updated via `UpdateGoToSiteButtonText()` on startup and whenever Settings closes.
4. **Configurable date format**: `AppConfig.DateFormat` (default `dd/MM/yyyy HH:mm`, the Europe/London convention), edited via a text field in `SettingsForm`, applied through a `Grid_CellFormatting` handler (converts `LastModifiedUtc` to local time, then formats) rather than baked into the model - so changing it takes effect immediately via `_grid.Refresh()` without needing a fresh scan.
5. **About dialog** (`AboutForm.cs`): Exeter College logo (`exeter-college-black-text.png`), app title, "Developed by Simon Rundell, Department of Cybersecurity and Digital Technologies, Exeter College", and the same CC BY-NC-SA 4.0 precis as `LICENSE`/`README.md` with a clickable link to the canonical page.
   - First layout attempt used a single-column `TableLayoutPanel`, which sizes its one column to a shared width derived from *all* child controls - this clipped the licence link regardless of that control's own `Width`/`AutoSize` settings, and took two rounds of width-nudging to correctly diagnose before switching approach. Fixed by rebuilding the layout on a `FlowLayoutPanel` (`TopDown`, `WrapContents = false`) instead, which stacks children at their own natural size with no shared-width constraint to fight. **Lesson**: when a WinForms auto-sized control is being clipped and nudging its explicit `Width` doesn't fix it, check whether a parent `TableLayoutPanel`'s auto-sized column (not the control itself) is the actual constraint, before trying another width value.

## Phase 4 - genuinely standalone single-file publish

The user reported: publish settings looked already configured (a `FolderProfile.pubxml` existed with `SelfContained`/`PublishSingleFile`/the exact target folder requested), but moving just the published exe elsewhere broke it - the About dialog's logo went missing. Root cause: `PublishSingleFile` only bundles *managed* .NET assemblies into the exe. It does **not** touch `Content`/`None` items (the icon and logo PNG were being copied to the output folder as loose files via `CopyToOutputDirectory`, loaded at runtime via `Path.Combine(AppContext.BaseDirectory, ...)`) - those always stayed as separate files the exe depended on being next to.

Fixed in two layers:

1. **App assets (icon, logo)**: changed from `<None Update>` + `CopyToOutputDirectory` to `<EmbeddedResource>` in the `.csproj`, loaded at runtime via a new `Services/EmbeddedAssets.cs` helper (`Assembly.GetExecutingAssembly().GetManifestResourceStream(...)`, matching by filename suffix rather than hardcoding the full dotted resource name, to avoid namespace-mismatch fragility). Used from `MainForm`, `DocumentViewerForm`, and `AboutForm` in place of the old `File.Exists`/`Path.Combine` pattern. `ApplicationIcon` in the csproj is untouched and unrelated - that's the exe's own Win32 icon resource, read at build time regardless of this runtime-loading mechanism.
2. **Native interop DLLs**: embedding fixed the app's own assets, but publishing then revealed a second, unrelated problem - WebView2/WPF interop pulls in several *native* (non-.NET) DLLs (`WebView2Loader.dll`, `D3DCompiler_47_cor3.dll`, `PresentationNative_cor3.dll`, etc.) that `PublishSingleFile` never bundles regardless of embedding, since that mechanism only applies to managed assemblies. Fixed by adding `<IncludeNativeLibrariesForSelfExtract>true</IncludeNativeLibrariesForSelfExtract>` to `FolderProfile.pubxml`, which bundles these into the exe too and self-extracts them to a per-user cache folder at first run.

Also trimmed two more loose files that showed up in the publish folder, scoped to the publish profile only (not the main csproj, so normal dev builds keep them): `<AllowedReferenceRelatedFileExtensions>none</AllowedReferenceRelatedFileExtensions>` (stops the WebView2 NuGet package's own `.xml` IntelliSense docs being copied out) and `<DebugType>embedded</DebugType>` (embeds our own debug symbols in the exe instead of a separate `.pdb`).

Verified directly: `dotnet publish -p:PublishProfile=FolderProfile` now produces a publish folder containing exactly one file, `SharePointScraper.exe` (~163MB, self-contained). Not yet verified: actually running that single exe after moving it to a different folder on a real machine (this assistant can build/publish but cannot launch the GUI in its sandboxed environment) - worth confirming end-to-end next session.

## Open items

- Confirm the periodic re-scan (`RescanPeriodicallyAsync`) has actually been observed running end-to-end over multiple cycles, not just the initial scan - not yet confirmed in conversation, only inferred from a screenshot of a completed initial scan.
- The `GetWithThrottleAsync` method currently logs the full raw response body to the file log on every call - fine for a local file, but worth remembering if log files are ever shared back into chat for debugging (unlike cookie values, response bodies are just student file metadata, not credentials, but still worth a reminder before pasting a whole log file into chat).
- No automated tests exist. Given the throttling/timing-sensitive nature of this code and how much manual back-and-forth it took to find the real bug, worth considering at least a unit test around the `ODataList<T>` deserialization specifically, so a regression here is caught immediately rather than silently reproducing the multi-day debugging session.

## Files

- `SharePointScraper/MainForm.cs` - main window: sign-in tab (WebView2), results grid, auto sign-in detection, scan orchestration, periodic rescan wiring, opens `DocumentViewerForm` on row selection (user-initiated only).
- `SharePointScraper/SettingsForm.cs` - modal settings dialog (class list, folder structure, throttle delay/jitter, date format).
- `SharePointScraper/AboutForm.cs` - modal About dialog (logo, credit, licence).
- `SharePointScraper/DocumentViewerForm.cs` - secondary window showing a student's file live in Office Online.
- `SharePointScraper/Services/SharePointClient.cs` - throttled REST crawler, now with the fixed `ODataList<T>` deserialization and the fast per-student `$expand` query.
- `SharePointScraper/Services/FileLogger.cs` - one timestamped log file per run under `log/`.
- `SharePointScraper/Services/EmbeddedAssets.cs` - loads the icon/logo from embedded assembly resources rather than loose files, for genuine single-file publish.
- `SharePointScraper/Config/AppConfig.cs` - multi-class config, date format, `.config.json` loader/saver.
- `SharePointScraper/Models/SpFileRecord.cs` - one row of output (student, assignment, filename, last modified, size, computed seconds-since-modified, Office Online open URL).
- `SharePointScraper/Properties/PublishProfiles/FolderProfile.pubxml` - self-contained single-file `win-x64` publish profile, publishing to `bin\Release\net8.0-windows\publish\win-x64\`.
