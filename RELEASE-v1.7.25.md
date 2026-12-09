# 1.7.25 — count the 400-character cloud path limit the way Microsoft does

The supervisor sent files to manual review with "Cloud path is N characters and exceeds Microsoft's 400-character SharePoint/OneDrive limit" when the path was well within the limit. It measured the URL-encoded path, so every space counted as three characters (`%20`) and an en dash as nine. Microsoft counts the decoded path from `sites/...`, without the host or a leading slash. On a 400,524-file production library the old count flagged 232 files; with the decoded count none are over, and the longest path is 396 characters.

Review items that were flagged this way go back to the queue on the next cycle and sync normally. A path that really is over the limit stays in review, and the message now says how many characters to remove from a folder or file name. The supervisor does not shorten names itself, because renaming would break references such as AutoCAD xrefs; once someone shortens the path, the new path syncs and the old review item clears.

Validation: two new cloud-recovery regressions (decoded length at the 400/401 boundary with spaces and an en dash; requeue of a falsely flagged review item while a real one stays), which fail on 1.7.24. The existing duplicate-guard and progress regressions pass. The fixed check was run over that library's file inventory. Not exercised against a live tenant.
