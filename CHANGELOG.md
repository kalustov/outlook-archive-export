# Changelog

## 1.1.0 - 2026-12-10

### ArchiveExport.ps1 1.1.0

- Keeps Windows from going to sleep while the script runs (`SetThreadExecutionState`; the display
  can still turn off). The request is released when the script ends. `-AllowSleep` turns this off.

## 1.0.0 - 2026-12-10

First release. Tested on a full export of an Online Archive (about 109,000 items, 14 GB,
2011-2023) and of a primary mailbox (2024-2026), including automatic recovery from lost
connections to Exchange.

### ArchiveExport.ps1 1.0.0

- Exports an Exchange Online archive or mailbox into one PST per year, or several years into one
  PST (`-Combine`, `-Year ..2015`).
- Copies items with Extended MAPI `CopyMessages` in a separate session on the signed-in Outlook
  profile; the source is opened read-only.
- Year of an item: sent date (fallback received, then created); calendar items by start; a
  recurring series in every year it spans.
- Resumable: items already in the PST are found by `PR_SEARCH_KEY` and not copied again; a year
  can be topped up later with the same command.
- Skips Deleted Items, Junk Email, Sync Issues, Outbox and system folders; `-SkipFolder` for more.
- Contact folders are not split by year: `-Contacts` exports them into one file,
  `<prefix>_Contacts.pst`.
- `-PlanOnly`, `-OutDir`, `-FilePrefix` (for example `Mailbox`), `-KeepAttached`, `-BatchSize`,
  `-MaxRetries`.
- Stops with an explanation if the source is in Cached Exchange Mode.
- Per-folder check file `<prefix>_<year>.check.csv` and a log per run.

### ArchiveInventory.ps1 0.1.3

- Read-only inventory of an Outlook store: folders, items and size per year, PST policies, free
  disk space, `.msg` and (with `-TestPst`) PST checks.

### tools/ExportPilot.ps1 0.1.3

- Pilot that copies one folder and a few recurring series into a test PST.
