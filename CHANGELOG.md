# Changelog

## 1.3.0 - 2027-01-02

### ArchiveExport.ps1 1.3.0

- `-Contacts` also writes the contacts to a table, `<prefix>_Contacts.csv`, which can be read
  without Outlook: one row per contact or contact group, with the folder, normal e-mail addresses
  instead of internal Exchange ones, and the members of groups. The PST is made as before and
  remains the complete copy. The table is written anew in every run.

### Documentation

- README: the contacts table and how to open it in Excel without losing the `+` of phone numbers.

## 1.2.3 - 2027-01-02

### ArchiveExport.ps1 1.2.3, ArchiveInventory.ps1 0.2.1, ExportPilot.ps1 0.1.4

- Fix: the scripts stopped at "Connecting to Outlook" with "Call was rejected by callee"
  (0x80010001) when Outlook was still starting or busy. They now try again for up to 3 minutes
  and then stop with an explanation.
- ArchiveExport.ps1 and ArchiveInventory.ps1 also say that they start Outlook in the background
  when no profile is given.
- If Outlook is already running with another profile than `-OutlookProfile` or the settings file
  name, ArchiveExport.ps1 and ArchiveInventory.ps1 use the running profile and warn instead of
  stopping: an online archive is the same in every profile.
- ArchiveExport.ps1 still stops if the mailbox is in Cached Exchange Mode, and now also if Outlook
  does not say whether the primary mailbox is cached. ArchiveInventory.ps1 warns in both cases.
- Fix: with `-OutlookProfile`, Outlook could still open the default profile. The scripts now start
  Outlook with the `/profile` switch, minimized, and close it at the end unless its window was
  opened. Without a profile they no longer call `Logon`, which could ask for a profile.
- ArchiveExport.ps1 no longer claims that the rest of a year is still in the mailbox when the
  archive already holds mail of 31 December; the note says what is known.
- If the store is not found, the message names the profile in use, the other profiles and, in
  ArchiveExport.ps1, the stores of the profile.

### Documentation

- README: section on viewing the PST files without Outlook (STViewer).

## 1.2.2 - 2026-12-16

### ArchiveExport.ps1 1.2.2

- Fix: the time estimate failed with "Value was either too large or too small for an Int32"
  after every batch when more than 2 GB were to be copied (Windows PowerShell 5.1 and
  PowerShell 7). Each folder then stopped after three batches and was reported incomplete.
  Items already copied were not duplicated; running the same command again copies the rest.

### Documentation

- README: rewritten for new users: what the scripts are for, an example of the output, a
  step-by-step quick start and a troubleshooting section.
- README: "Regular maintenance" section with the yearly January export of the year the archive
  policy has completed and the quarterly `-PlanOnly` check for mail moved into the archive by hand
  (topped up in a small `-Combine` file).

## 1.2.1 - 2026-12-16

### ArchiveExport.ps1 1.2.1

- The PST files are created and opened in Outlook before the separate MAPI session starts, so
  the Outlook profile is not changed while that session uses it. (A run in PowerShell ISE had
  stopped at creating the first PST; the cause is not certain.)
- Stops with an explanation if a group policy forbids PST files (DisablePST, PSTDisableGrow).
- Warns when run in PowerShell ISE, which does not show the progress bar.

## 1.2.0 - 2026-12-12

### ArchiveExport.ps1 1.2.0, ArchiveInventory.ps1 0.2.0

- `-OutlookProfile`: if Outlook is not running, it is started in the background with this
  profile and closed again at the end; if Outlook runs with another profile, the script stops
  with an explanation. Without the parameter the running or default profile is used, as before.
- Optional settings file `OutlookArchiveExport.settings.psd1` (example:
  `OutlookArchiveExport.settings.example.psd1`) with `OutlookProfile`, `OutDir` and `SkipFolder`;
  command line values override it. `-SettingsFile` points to another file.
- Outlook no longer has to be open before a script is started.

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
