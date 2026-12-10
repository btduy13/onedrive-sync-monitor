# OneDrive Sync Monitor: multiple libraries

On managed PCs, use the matching `OneDriveSyncMonitor-MultiLibrary-AllInOne-vX.Y.Z-PowerShell-OneClick.ps1` as the preferred one-file installer. It contains the exact ZIP payload, verifies its SHA-256 before extraction, detects local OneDrive/SharePoint mappings, and asks no setup questions. Run it from an ordinary PowerShell window as the Windows user who owns the OneDrive mappings:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\OneDriveSyncMonitor-MultiLibrary-AllInOne-vX.Y.Z-PowerShell-OneClick.ps1
```

The matching EXE is a convenience package only; use it if company policy permits it. `Setup-MultiLibrarySync.cmd` in the matching ZIP remains the transparent fallback. No site, folder, or machine name is hard-coded in multi-library mode.

Double-click the tray icon, or choose **Mở bảng theo dõi**, to open the dashboard. It shows whether the alert monitor and multi-library sync supervisor are running, each library's status, tracked and pending file counts, last-cycle transfers, last check time, local/cloud paths, and errors. It refreshes every 10 seconds and never initiates a repair by merely opening the window. The tray menu **Trạng thái từng thư viện** still opens the raw `%LOCALAPPDATA%\OneDriveSyncMonitor\libraries\status.json` for IT. Each library has its own `config.json`, `permission.json`, `state.json`, `scan.json`, and `status.json` under a stable ID. `Discovered` means local mapping only. `ReadVerified_WriteNotVerified` means Graph read access works. `WriteVerified` means a unique remote test file was written and read back. `Scanning` means the initial local traversal is incomplete. `Monitoring` means at least one verified local/cloud baseline exists and the repair loop is running. `BaselineRequired`, `Pending`, `NeedsReview`, and `Blocked` are not success states.

Version 1.6 adds UI tabs for the actual pending paths, supervisor/Graph controls, IT alert settings, webhook enrollment, and the monitor log. Select a library in **Tổng quan** before inspecting **Hàng đợi**. The pending count is a work queue, not a count of failed uploads. Manual **Máy → cloud** or **Cloud → máy** actions apply only to the selected pending file, require confirmation, and temporarily pause the supervisor. They may replace the opposite copy, so inspect both versions first. The webhook is accepted through a hidden input, protected with Windows DPAPI for the current user, and never displayed again. If company policy blocks the EXE installer, use the hash-verified PowerShell one-file installer above rather than weakening Defender or application-control policy.

Initial cloud sign-in, if needed, must run in the logged-in Windows account:

```powershell
$app = "$env:LOCALAPPDATA\OneDriveSyncMonitor\MultiLibrarySync.ps1"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File $app -Authenticate -Once
```

Verify write access for **one selected library** by passing its ID from `status.json`:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File $app -Authenticate -VerifyWrite -LibraryId <library-id>
```

This creates a unique `OneDriveMonitor-PermissionProbe-*.txt` test artifact, writes and reads it through Graph, then removes the local temporary copy and matching cloud copy. It does not grant permissions or upload existing production files. The verification command checks only the selected library. Other libraries continue in read-only status until independently verified. An expired Graph cache requires another foreground sign-in. The background supervisor reports `Blocked` instead of waiting indefinitely for a hidden sign-in prompt.

After write verification, a newly saved hydrated local file is created in the matching cloud library with a create-only operation. Empty files are created as cloud file items; larger files use an upload session. The app reads cloud content back before recording a verified baseline, including files above 250 MB when the temporary drive has enough free staging space. Later local-only changes are pushed, and cloud-only changes to that tracked file are pulled. Concurrent edits, independent deletions, cloud-only files with no baseline, placeholders, and different initial copies require review. The initial scan is incremental; a large library takes multiple cycles. `Scanning` means this first pass is still traversing folders, not that files were synchronized. FileSystemWatcher places newly saved local files ahead of older backlog entries, with a 60-second quiet period before repair. No bulk download or blind overwrite is performed. A `Pending` or `BaselineRequired` library is not proof that every file is synchronized; inspect its pending count, error, and most recent cycle.

When safe recovery is enabled, the alert monitor also watches the multi-library supervisor. If auto-start remains enabled but its process disappears, the monitor starts only its installed script. It respects an operator pause and interactive repair, checks the exact startup command and supervisor mutex, and waits five minutes before another attempt. After three restarts in one hour it raises a Critical `Library.SupervisorCrashLoop` alert that quotes the last line of `libraries\supervisor-error.log`, and it waits 30 minutes between attempts. A running but stalled supervisor is reported, not forcibly killed.

Email remains controlled by the existing **Send mail to IT** setting. The installer preserves the current setting and never embeds a Power Automate webhook.

## Updates

The monitor checks the configured GitHub release at monitor start, daily at `UpdateTime` (default 04:15, in `ForcedSyncTimeZone`), and when someone presses **Cập nhật ngay** on the dashboard. The button works at any hour, even when automatic updates are off. The old 24-hour check timer no longer exists.

1. If a forced sync is running, the update records `Deferred` and retries at the next cycle. An update never runs during a forced sync.
2. The monitor downloads the matching `OneDriveSyncMonitor-MultiLibrary-AllInOne-vX.Y.Z.zip` and `.zip.sha256` assets and checks the checksum and `version.json`. A ZIP without the required payload or with a different `version.json` is rejected before the installed app stops.
3. The updater copies the current program files to `.previous\`, stops the monitor, supervisor and tray, then runs the same multi-library setup path as a manual upgrade. Local state and an operator pause are preserved.
4. The new monitor must log its start within 3 minutes. If it does not, the updater restores `.previous\`, restarts the old version and records `Failed`. After a verified update it deletes `.previous\`.

`update-status.json` in the install folder records the outcome in `Result`, with the reason in `Detail`: `UpToDate`, `Updating` (the updater is working; a monitor that starts within 10 minutes does not check again, and after 15 minutes without a version change it records `Failed`), `Updated`, `Deferred`, `Failed`. After `Failed` the monitor does not retry the same version automatically for 6 hours. **Cập nhật ngay** ignores that back-off.

This feature only installs a newer published release, not an unpublished local build. Certificate-based backup still requires an IT-verified manual update: automatic updates are off there and **Cập nhật ngay** is refused with `Failed`.

### Updates through GitHub CLI

If GitHub CLI (`gh.exe` with a valid GitHub, Inc. signature) is installed and the Windows user that runs the monitor has signed in with `gh auth login`, the monitor checks and downloads releases through `gh`. That channel is authenticated, so it has no anonymous API rate limit and keeps working if the repository becomes private. No setting is needed, and the checksum and ZIP checks are the same. If `gh` is missing, unsigned, signed out, fails or hangs (30 s per call, 120 s for the download), the monitor logs one `WARN` and uses the anonymous HTTPS path in the same check. `monitor.log` shows `INFO update check via gh` or `INFO update check via https`. Signing in stores that user's GitHub token on the machine, so do it only where IT allows it. To check the sign-in, run `gh auth status --hostname github.com` as that user.

## Daily forced sync

Goal: the team finds current SharePoint data on the share every morning. The supervisor runs one forced sync a day at `ForcedSyncTime` (default 05:00 Vietnam time). The run starts at the supervisor's first cycle after the due time, and always only within `ForcedSyncCatchUpHours` (default 3) of it, even when the supervisor was running at the due time. Later, the day is recorded as `Failed` with the summary "missed" and is not run. While sync is paused (`supervisor.stop` exists) the supervisor starts no forced run, scheduled, catch-up or manual; it waits, and waiting alone does not use up the day. **Đồng bộ ép buộc ngay** on the dashboard runs one at the next cycle, at any hour. It is refused while `forced-sync.json` says Running, even with a stale heartbeat. A request older than a run's start is satisfied by that run and deleted when it ends.

Cloud changes OneDrive has not applied for over 24 hours no longer keep a run `Incomplete`. The library entry counts them in `StaleAwaiting` (the first 20 paths stay in `NotAppliedPaths`), and the dashboard shows "N thay đổi trên cloud quá 24 giờ chưa về máy".

The dashboard headline is green only when nothing is wrong. It turns red for a Critical issue in the monitor's `state.json` (for example OneDrive.exe not running), and amber for a monitor warning, a monitor `state.json` older than 5 minutes, a `status.json` that fails to read 3 times in a row, or a forced sync that has not run today on schedule.

For each library the run reads every cloud change, sweeps the whole local library, transfers everything that is ready, then waits for OneDrive for up to `ForcedSyncSettleMinutes` and reports. It uses the same decision rules as a normal cycle. It never uploads a file OneDrive has not synced (the only exception is the stall rescue), never overwrites a local file without a verified baseline hash, never downloads online-only files, never deletes on either side and never resolves `NeedsReview` items. It cannot make OneDrive download a file. It reports cloud changes OneDrive has not applied.

The dashboard shows the last run: `Completed` (**Hoàn tất**), `Incomplete` (**Chưa hoàn tất**), `Failed` (**Thất bại**), with per-library counts. Files in review do not block `Completed`. The Vietnamese guide, `README-OneDriveSyncMonitor-vi.md`, lists every label.

Options in the monitor's `config.json`, `%LOCALAPPDATA%\OneDriveSyncMonitor\config.json`:

| Option | Default | Meaning |
|---|---|---|
| `ForcedSyncEnabled` | `true` | Daily run on or off |
| `ForcedSyncTime` | `"05:00"` | `HH:mm`, 24-hour |
| `ForcedSyncTimeZone` | `"SE Asia Standard Time"` | Windows time zone id, also used by `UpdateTime` |
| `ForcedSyncMaxMinutes` | `150` | Deadline for one run (30 to 600) |
| `ForcedSyncSettleMinutes` | `30` | Longest wait for OneDrive (0 to 120) |
| `ForcedSyncCatchUpHours` | `3` | How late a missed run may still start (0 to 12) |
| `UpdateTime` | `"04:15"` | Daily update check |

After each run the monitor sends one report through the alert webhook. The payload has a `subject` field, `Forced sync <Status>: <computer> (run <yyyyMMdd-HHmm>)`, which is empty for normal alerts. Use it as the email subject in the Power Automate flow. Add a flow rule: if no report with `reason` equal to `forced-sync` has arrived by 06:30, alert IT. No report means the server is off, logged off, or the product is down.

The product runs in the logged-on Windows session. The server account must stay logged on, so set auto-logon after a reboot. While logged off, the product cannot run or alert.

## Pausing sync

An operator pause (the dashboard **Tạm dừng đồng bộ** button) stays until someone presses **Tiếp tục đồng bộ**. It survives updates. The monitor warns IT (`Library.Paused`) when it lasts over 60 minutes, and no forced sync runs during it: IT receives a `Failed` report, "No forced sync ran: sync is paused." A temporary pause from a manual action (resolve a file, sign in, verify write) ends by itself. If the process that paused sync has exited, the monitor resumes sync. A temporary pause (dashboard action, installer, updater) during a forced sync ends that run `Incomplete` with a summary saying it was paused, and does not use up the day: when the pause lifts before the run's original deadline, the supervisor starts a continuation run `<RunId>-2` (then `-3`), Trigger `Resume`, with the same deadline.

## Alerts

- `Library.SupervisorCrashLoop` (Critical): three or more restarts in one hour. The message quotes the last `supervisor-error.log` entry.
- `Library.Retrying` or `Library.Pending` (Warning): a library has retried for 60 minutes, or has had pending files for 60 minutes with no transfer.
- `Alert.ConfigUnreadable` (Critical): `config.json` cannot be read. The monitor keeps its last good settings.
- `Library.Paused` (Warning): an operator pause over 60 minutes.

## Known limits

- Releases are not code-signed. The SHA-256 checksum comes from the same release as the package, so it detects a damaged download but does not prove who built it.
- The forced sync cannot make OneDrive download a file. It reports the cloud changes OneDrive has not applied.
- Nothing in 1.8.0 was exercised against a live Microsoft 365 tenant before release. Watch the reports and alerts closely for the first days.
