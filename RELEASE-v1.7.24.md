# 1.7.24 — stop creating OneDrive conflict copies

The supervisor no longer uploads a local file that the OneDrive app has not synced yet just because `HandoffMinutes` has passed. Uploading such a file through Graph left OneDrive to find a different cloud version later, and OneDrive then kept both as `<name>-<COMPUTER>.<ext>`. The logs showed this pattern from 2 to 14 October. Such files now stay queued and are listed as stuck on the dashboard. The supervisor uploads them itself only while the alert monitor reports a OneDrive stall.

OneDrive conflict copies (`<name>-<COMPUTER>.<ext>`, `<name>-<COMPUTER>-2.<ext>`, ...) are never uploaded by the supervisor, because doing so raced OneDrive again and produced the numbered copies. A conflict copy that OneDrive has already synced is still verified and recorded. One that OneDrive has not synced is shown as stuck with the advice to compare it with the original and keep one. A create-only transfer of a conflict-copy name enters manual review.

New cloud files are checked after upload (simple upload, upload session and empty file). If the service stored the file under another name or folder, the supervisor deletes that item (it goes to the SharePoint recycle bin) and sends the path to manual review. Upload sessions still send no conflict behaviour, because item fields in the request body caused SharePoint 400 responses.

Validation: new duplicate-guard regressions (conflict-copy name matching, hand-off waiting and stall rescue, in-sync conflict copies, refused conflict-copy creation, renamed-upload cleanup for both upload paths), plus the existing cloud recovery and progress regressions. Not exercised against a live tenant.
