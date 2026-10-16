# 1.7.23 — visible library-cycle progress

Library cycles publish their current stage before loading state, connecting to Graph, checking permission, reviewing conflicts, scanning, reading cloud changes, preparing transfers and saving results. Both per-library and aggregate status are updated, including foreground write verification. A new cycle no longer leaves the previous cycle's Blocked message on the dashboard.

The dashboard displays the stage, the item being reviewed where available, and the last progress timestamp. An in-progress stage older than five minutes is explicitly marked as having no new progress, not as successful sync. Scanning and write verification alone no longer produce the "everything synced" banner.

Review maintenance yields between items after a 15-second budget; an individual in-flight file/network operation can exceed that budget. Conflict checks retain rotation, content comparison and overwrite protections. The already-loaded state is reused rather than decoding the large state file again at the beginning of a cycle.

Validation: cloud recovery regressions, progress publication during a simulated Graph failure, aggregate status recovery after verification, preservation of other libraries and counters, bounded review rotation, and compiled Windows dashboard status formatting.

This is progress reporting and bounded maintenance, not a claim that remote networking or every content conflict is repaired. Install on the affected Windows account and inspect the new stage and timestamp to diagnose any remaining stall.
