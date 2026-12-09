# 1.7.28: OneDrive restarts that come back, updates through GitHub CLI

**OneDrive restart.** When "Tự khởi động lại OneDrive khi kẹt" restarted a stalled OneDrive, the new OneDrive.exe was started after only 60 seconds, often while the old one (slow to close with a large library) was still exiting. The new copy handed off to the closing one and quit, so OneDrive stayed off. Nothing checked the result, and the 2-hour cooldown hid the failure. Now:
- The monitor waits up to 2 minutes for OneDrive to close, and stops it forcibly only if it is still running.
- It starts the same OneDrive.exe the user runs (per-user or per-machine install), checks that it is still running 30 seconds later, and tries once more if not.
- A failed restart is logged as ERROR, and the normal start-if-stopped recovery retries every 5 minutes instead of 30.
- Only the current user's OneDrive is counted. Another signed-in user's OneDrive no longer hides a stopped one.

**Updates through GitHub CLI.** If `gh` is installed, signed by GitHub and signed in (`gh auth login`), the automatic update finds and downloads releases through it. Otherwise it uses anonymous HTTPS as before. The SHA-256 and package checks are unchanged.

**Oversized status file.** A status.json bloated by earlier versions (1.28 GB on one machine, which crashed the supervisor every few minutes) is now rewritten instead of read. Each library adds its row back on its next cycle.

Includes 1.7.27: UTF-8 status files, safer manual actions, sync engine and alert fixes.

Validation: new regressions for the OneDrive restart (slow exit, forced stop, start that never comes up, two installs, another session) and for gh updates (download and checksum, mismatch, signed out, hang, unsigned gh, package outside staging), checked against a copy of the real 1.28 GB status file, plus all existing suites. The restart was not run against a live OneDrive.
