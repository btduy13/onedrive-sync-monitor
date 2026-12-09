# 1.7.26 — usable review list and no stale "Mất ánh xạ" rows

**Review list ("File cần xử lý").** The list no longer jumps back to the first file every time the dashboard refreshes or a new file arrives. Each refresh rebuilt the library list, which briefly deselected the library and cleared the review list; the selected files, the current file and the scroll position are now kept. Several files can be selected (Ctrl+click, Shift+click, Ctrl+A), and "Giữ cả hai", "Giữ bản máy", "Giữ bản cloud" and "Bỏ qua file" apply to all of them after one confirmation, with a summary of how many succeeded and why the rest did not. "Xem bản cloud" and "Mở trên máy" work on one file at a time.

**"Mất ánh xạ" rows.** OneDrive gives a library a new id each time it is re-linked, for example after a sign-out or a reinstall. The old id stayed on the dashboard as "Mất ánh xạ" forever and raised an IT warning each cycle. An old entry is now dropped when the same local folder or the same SharePoint library is synced again. A library that is no longer synced anywhere is still reported.

Includes 1.7.25: the 400-character cloud path limit is counted on the decoded path, as Microsoft does, and items wrongly flagged by the old count return to the queue.

Validation: new regressions for re-linked libraries (same folder, same library URL with different encoding, a really missing library) and for the review list (scroll, current row and selection kept across two refreshes with files added and removed; one request per selected file; ignore without a direction; partial-failure summary). The existing cloud recovery, duplicate-guard and progress regressions pass. Not exercised against a live tenant.
