# 1.7.22 — cloud folder conflict recovery

- A folder-create HTTP 409 now triggers up to three exact-name lookups under the original parent ID. An existing folder is reused; a file is never treated as a folder. An unresolved conflict enters manual review instead of repeating indefinitely.
- Folder listings follow pagination beyond the former 20-page cutoff. Repeated pagination links or the 200-page safety bound produce an explicit incomplete-listing error, never a false "not found" result used to create a duplicate.
- The Graph read probe retries a transient failure once and distinguishes timeout, HTTP 401 and HTTP 403. The original exception is retained. An actual network or access problem still requires recovery on the affected machine.
- Saved pending/review counts and transfer history remain visible when a library fails before cloud resolution.

Validation: `tests/Test-CloudRecovery.ps1` exercises nine isolated regression scenarios on Windows PowerShell 5.1 and PowerShell 7. No production files are changed by these tests.

Install the new package on the affected Windows account. Existing content conflicts still require choosing which copy to keep. This release does not automatically overwrite conflicting files or change tenant permissions.
