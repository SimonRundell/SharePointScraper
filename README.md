# SharePoint Live Marking Tool

A .NET 8 WinForms tool for tracking student coursework on a college SharePoint site, built to replace a manual workflow: signing in to SharePoint, navigating to each student's folder, and opening their most recent file as an editor to watch and comment on their work live.

## What it does

1. Sign in to the class's SharePoint site once (normal Microsoft 365 SSO/MFA) via an embedded browser tab.
2. Once signed in, the app automatically scans every student's folder tree and finds each one's most recently modified file.
3. Results appear in a grid - one row per student, their latest file, and when it was last modified.
4. Selecting a row opens that file live in its Office Online editor, in a separate window, using the same signed-in session - no second sign-in needed.
5. In the background, the app periodically re-scans (every few minutes, configurable) so the grid stays current without any manual action.

## Why it's built this way

No Azure AD app registration is available for this tool, so it can't use Microsoft Graph with a proper app registration. Instead it piggybacks on the user's own interactive browser session: an embedded WebView2 control handles sign-in, and the app lifts the resulting session cookies to drive the classic SharePoint REST API (`_api/web/...`) directly - the same mechanism SharePoint's own web UI uses.

Every request is deliberately throttled (configurable delay + jitter between calls, with backoff on 429/503 responses) and made one at a time, never in parallel. This is a hard requirement, not a tuning knob to casually relax: an earlier, faster version of this kind of tool got the user's account temporarily suspended by IT for hitting SharePoint too aggressively.

## Using it

- **Load [class name]** - navigates the embedded browser to the currently selected class site and starts sign-in; the button label always shows whichever class is currently selected in Settings. Once signed in, scanning starts automatically.
- **Settings** - choose which class to scan (an editable list, since classes change each year), which folder structure that site uses (`Student Work/Working Files` or `Student Work/Submitted Files`), the throttle delay/jitter, and the date format used to display "Last Modified" (default `dd/MM/yyyy HH:mm`, the Europe/London convention).
- **About** - shows the Exeter College logo, author/department credit, and the licence this app is released under.
- The grid shows one row per student: their assignment, filename, last modified date/time, size, and seconds since last modified. Selecting a row (a deliberate click, not automatic on load) opens that student's latest file live for review/comment.
- A progress bar and status label show scan activity; the cursor shows an hourglass while a scan is in progress.

## Configuration

Settings are stored in `.config.json` next to the executable, created with defaults on first run. Everything in it is also editable from the Settings window except the tenant root URL.

## Logs

Every run writes a full timestamped log (every request made, every response received, every error) to `log/run_yyyyMMdd_HHmmss.log` next to the executable. The on-screen log was removed once this was in place - the log files are the full record of what happened on any given run.

## Requirements

- .NET 8 SDK
- Windows, with the WebView2 runtime (bundled with recent Windows/Edge installs)
- A Microsoft 365 account with access to the target SharePoint site

## Building and running

```
dotnet build
dotnet run --project SharePointScraper
```

## Publishing a standalone exe

```
cd SharePointScraper
dotnet publish -p:PublishProfile=FolderProfile
```

Produces a single self-contained `SharePointScraper.exe` (no loose DLLs, icon, or logo file alongside it - everything is embedded, including the .NET runtime) at:

```
SharePointScraper\bin\Release\net8.0-windows\publish\win-x64\SharePointScraper.exe
```

That one file can be copied anywhere and run on its own on a 64-bit Windows machine - no .NET install, no other files needed. It's large (~160MB) because it carries its own runtime; this is expected for a self-contained single-file publish.

## License

This project is licensed under the [Creative Commons Attribution-NonCommercial-ShareAlike 4.0 International (CC BY-NC-SA 4.0)](https://creativecommons.org/licenses/by-nc-sa/4.0/) license.

In short, you are free to share and adapt this work, provided you:

- **Attribute** - give appropriate credit and indicate if changes were made.
- **NonCommercial** - don't use it for commercial purposes.
- **ShareAlike** - distribute any derivative work under the same license.

See [LICENSE](LICENSE) for the full summary, or the link above for the complete legal text. The same summary, plus author/department credit, is also shown in-app via the **About** button.

## Credit

Developed by Simon Rundell, Department of Cybersecurity and Digital Technologies, Exeter College.
