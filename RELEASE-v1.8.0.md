# 1.8.0: a forced full sync every morning, safer updates, a hardened engine

**Forced sync at 05:00.** Once a day (default 05:00, `SE Asia Standard Time`) the supervisor runs a full forced sync of every library, so the share is current when the team starts work. It can also be started from the dashboard ("Đồng bộ ép buộc ngay").
- Stages: read every cloud change since the last run, sweep the whole local tree once, transfer the whole queue (end-of-day files included), then settle for up to 30 minutes while OneDrive applies what is left. Hard limit 150 minutes.
- The run resumes after a crash or restart under the same run id. A pause from a dashboard action or an update stops it; it continues as `<run>-2` when the pause lifts, before the deadline. An operator pause ends the day's run.
- A missed run (machine off or supervisor stopped) is caught up within 3 hours of the due time, otherwise recorded as missed.
- The result (Completed, Incomplete or Failed) goes to the webhook once per run with a `subject` field. It names every library's counts and the cloud changes OneDrive has not applied yet. A Power Automate rule that alerts when no report arrives by 06:30 is recommended.
- Options in config.json: `ForcedSyncEnabled`, `ForcedSyncTime`, `ForcedSyncTimeZone`, `ForcedSyncMaxMinutes`, `ForcedSyncSettleMinutes`, `ForcedSyncCatchUpHours`.

**No re-upload of deleted cloud files.** A file that OneDrive shows in sync but whose cloud copy is gone (deleted or renamed in SharePoint) is never uploaded again. It waits 24 hours for OneDrive to apply the change, then goes to manual review.

**Updates.** The monitor checks for an update at start, daily at `UpdateTime` (04:15) and on request ("Cập nhật ngay"). An update never starts during a forced sync; a deferred one is retried until 06:30, then the next day. The updater backs up the installed version, verifies the new one is running and rolls back if not. A failed install that rolls back to a version before 1.8.0 turns automatic updates off and logs why.

**Engine.** The cloud feed is drained completely with checkpoints; cloud changes OneDrive has not applied are tracked in `awaiting.json`; an interrupted download is repaired at start from a per-pull journal; one shared pause honours Graph `Retry-After`; stall signals are ignored for 30 minutes after OneDrive starts; a path that fails twice is left for the next cycle; state, status and config files are written atomically.

**Alerts and dashboard.** New alerts for a supervisor crash loop, a library stuck in Retrying or Pending for an hour, any sync pause over an hour, and an unreadable config. The dashboard headline now follows the monitor's own alerts, a stale status file and a missed forced run; big review lists and library states no longer freeze it. The company package now builds the tray instead of copying a prebuilt one.

**Requirements.** The server's user must stay logged on (OneDrive and the tool run in that session). The supervisor needs about 2 to 2.5 GB of memory at 400,000 files.

Validation: 14 suites, including a forced-sync suite, an end-to-end simulation that runs the real monitor, supervisor and cloud engine together over 15 simulated nights, an upgrade test from 1.7.28, and a stubbed scale run at 400,000 files (40 minutes). Every audit and QC fix has a test that fails when the fix is reverted. Graph, SharePoint, OneDrive and the server were stubbed; nothing was run against a live tenant.
