# 1.8.1: fixes from a second audit of the parts the tests never reached

A second audit ran eight review lanes over the code no test touched (Graph transfers, local file handling, crash recovery, install and upgrade, security, the monitor core, the dashboard, PowerShell pitfalls), aimed with the real shape of a 400,000-file library: 26,000 paths over 259 characters, 1,100 names with `[` or `]`, files up to 31 GB. It found 51 defects. None deleted or overwrote engineers' files in normal operation. This release fixes them.

**Dashboard (regression in 1.8.0).** The tray and dashboard showed the monitor and sync as stopped while they ran, because the process lookup failed. Fixed. A lookup that fails or hangs now reads "unknown", not "stopped", and data older than a minute turns the headline amber. "Open on this machine" only opens existing folders through Explorer; before, a file put in place of a folder would have been run.

**Uploads.**
- A path containing `[` or `]` could upload a neighbouring file's content under that name. The exact file is now always the one sent.
- Files above 10 MiB use a resumable upload session (before: one request up to 250 MB that a 120 second timeout cut off).
- A dropped connection is retried; a failed chunk resumes where the server says, instead of restarting or failing with 416.
- A large update re-checks the cloud version before its last chunk and goes to review if someone saved a newer one meanwhile.
- Graph `Retry-After` is honoured when the SDK reports it; more parallel connections.

**Local files.**
- A failed file replace during a download puts the user's file back at once.
- A folder that cannot be read, or one file with an invalid date, no longer hides its files while the sweep says complete: the forced sync ends Incomplete and names the folder.
- A cloud change counts as applied only when the local size and time match (before: any newer local date).
- A download is refused before it starts when the disk lacks space for it or the local file is read-only.
- Download work files end in `.tmp` so OneDrive does not sync them, and the supervisor ignores its own work files.
- A pulled file keeps the cloud's modified date. Names ending in a space or dot are handled.

**Monitor.**
- One long upload or download is no longer reported as "no progress" (which made the supervisor take over files OneDrive was still sending). A transfer that keeps restarting and finishes nothing for 12 hours is reported.
- The OneDrive restart on a stall never fires during a forced sync.
- A healthy OneDrive is no longer permanently Critical because of an online-status value that current OneDrive builds no longer use; failure counters alert on growth, not for ever.
- A damaged recovery record no longer switches supervisor restarts off. A supervisor busy with one large file is no longer reported unavailable. A clock set back no longer silences stuck-file reports.

**Install and update.**
- One installer at a time per user. A failed night upgrade from 1.7.x sends one alert saying it rolled back and that automatic updates are now off; a successful retry turns them back on, on the multi-library package too.
- A reinstall no longer breaks the bundled Graph runtime check.

**Known limits.** A folder the sync account cannot read keeps the daily report at Incomplete until its permissions are fixed or it is added to the ignore list. An upload in progress is not interrupted by a pause or by the forced-sync deadline. Releases are not code-signed.

Validation: 20 suites (6 new, about 90 new cases), each fix with a test that fails when the fix is reverted, the 15-night simulation, and an independent adversarial review of the merged code. Graph, SharePoint, OneDrive and the server were stubbed; nothing was run against a live tenant.
