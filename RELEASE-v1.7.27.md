# 1.7.27: audit fixes for sync safety, alerts and the dashboard

**Garbled paths fixed.** Folder names with an en dash or Vietnamese letters showed as "Projects Ã¢â‚¬â€œ Design" on the dashboard and in IT emails. Status files were read as Windows-1252 and written back, so the text grew on every cycle; on one machine status.json reached 1.28 GB. All status, config and state reads now use UTF-8. Existing garbled entries are rewritten within one full cycle. IT emails now keep Vietnamese text and emoji.

**Safer manual actions.**
- "Giữ bản cloud" now moves the replaced local file to `%LOCALAPPDATA%\OneDriveSyncMonitor\recovery\<date>\` instead of deleting it.
- A file that changed after the review list was shown can no longer be overwritten by a stale action. It must still be waiting for review.
- Manual actions hold the supervisor lock for their whole run. A supervisor started during the action no longer runs a cycle that writes an old state over the action's result.
- Bulk actions keep sync paused between files instead of restarting the supervisor for each file, and turn it back on at the end.
- The 30-minute per-file limit now works.
- Files being processed cannot be submitted twice.
- Closing the dashboard during a batch lets the batch finish in the background.

**Sync engine.**
- A new file uploaded with "fail if it exists" really fails now, instead of replacing a file created in SharePoint since the lookup.
- An expired cloud change feed (HTTP 410) restarts from a fresh feed instead of blocking the library on every cycle.
- Matching cloud changes to local files no longer scans the whole state for each item.
- An upload chunk is retried on server errors and timeouts.
- Updating an existing file no longer walks every folder level first.
- Temporary download files always use long-path form.
- A path of 248 or more characters no longer stops the whole library during the "file is open" check.
- Review and queue lists are updated in one pass instead of once per file, so a cycle no longer stalls when thousands of files are re-queued.
- The review clean-up and the 2,000-file queue window now rotate, so no item is stuck behind the same first entries.
- State files are flushed to disk before they replace the old copy. The previous copy is kept as `.last-good` and is used if the live file is damaged after a power cut. A damaged status file no longer stops the supervisor.
- A leftover registry entry for an old mount point no longer blocks the live library as a mapping conflict.

**Alerts and updates.**
- Normal working states (in progress, pending, retrying) no longer send IT emails when the supervisor moves between libraries.
- A failed install or update now restarts the previous monitor, tray and sync instead of leaving them off without an alert.

**Dashboard.** An oversized status.json or state.json is skipped with a warning instead of freezing the window. Only the selected library's state is parsed. Bulk confirmations list the file names.

Validation: three new regression suites (engine, supervisor, monitor/installer) plus the existing cloud recovery, duplicate-guard and progress/dashboard suites pass. Not exercised against a live tenant.
