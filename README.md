# Outlook Archive Export

PowerShell scripts that export an Exchange Online archive mailbox (**Online Archive**) into
**one PST file per year**, using only the classic Outlook that is already signed in. No admin
rights, no app registration, no extra modules.

Items are copied the way Outlook itself copies them (Extended MAPI `CopyMessages`), so messages,
attachments, calendar series and their exceptions keep all their properties. The archive is only
read: nothing in it is created, changed or deleted.

## Scripts

| Script | What it does |
|---|---|
| `ArchiveInventory.ps1` | Read-only check before an export: lists the stores of the Outlook profile, counts items and size per folder and per year, checks PST policies, free disk space, saving as `.msg` and (with `-TestPst`) creating a PST. |
| `ArchiveExport.ps1` | The export: one PST per year, or several years in one PST. Resumable. |
| `tools/ExportPilot.ps1` | Small pilot: copies one folder and a few recurring series into a test PST. Useful to check that Extended MAPI works in a new environment. |

## Requirements

- Windows with **classic Outlook** (Microsoft 365 Apps or Outlook 2016 or later) and a configured
  mail profile. New Outlook does not support automation.
- **Windows PowerShell 5.1** (built into Windows 10/11) or **PowerShell 7**. No modules are
  needed; a small C# helper for Extended MAPI is compiled at run time with `Add-Type`.
- PowerShell must have the **same bitness as Office** (normally 64-bit). The scripts check this.
- Run PowerShell **as a normal user**, not as Administrator. If Outlook is not running, the
  scripts start it in the background (and close it again at the end).
- PST files must be allowed in your organization (`ArchiveInventory.ps1` shows the relevant
  policies).

If scripts are blocked on your computer:

```powershell
Set-ExecutionPolicy -Scope CurrentUser RemoteSigned
Get-ChildItem -Recurse *.ps1 | Unblock-File
```

## Quick start

```powershell
# 1. What is in the archive? (read-only)
.\ArchiveInventory.ps1 -StoreName 'Online Archive - name@example.org'

# 2. Plan: items and size per PST file, nothing is copied
.\ArchiveExport.ps1 -StoreName 'Online Archive - name@example.org' -Year 2012-2023 -PlanOnly

# 3. Export: the small early years into one file, then one file per year
.\ArchiveExport.ps1 -StoreName 'Online Archive - name@example.org' -Year ..2015 -Combine
.\ArchiveExport.ps1 -StoreName 'Online Archive - name@example.org' -Year 2016-2023
```

The store name is shown in Outlook's folder pane and in the output of `ArchiveInventory.ps1`.
If your profile contains several archives (shared mailboxes), give the full name of yours.

## How the export works

1. **Plan.** The archive's folder tree is read with `Folder.GetTable` (items are not opened;
   about 5 minutes per 100,000 items). Each item gets its year:
   - mail and other items: **sent date**; if it is missing or implausible (before 1990, or more
     than a day after the received date) the received date, then the creation date;
   - calendar items: **start date**; a **recurring series** goes into every year from its first
     to its last occurrence (a series without an end: up to the current year). In a combined PST
     a series is stored once.
2. **Target.** `export\Archive_<year>.pst` (Unicode PST), opened in Outlook as
   "Online Archive <year>", with the archive's folder structure.
3. **Copy.** A separate Extended MAPI session on the same Outlook profile opens the archive
   read-only and the PST for writing, and copies items in batches with
   `IMAPIFolder::CopyMessages`.
4. **Resume.** Before a folder is copied, the script reads which items are already in the PST
   (by `PR_SEARCH_KEY`, which a copy keeps) and copies only the missing ones. If a run is
   interrupted (Ctrl+C, network, sleep), **run the same command again**. The same way, a year
   that is not complete in the archive yet can be topped up later.
   While it runs, the script keeps Windows from going to sleep (the display can still turn off;
   closing the lid still puts the computer to sleep). Use `-AllowSleep` to turn this off.
5. **Check.** `Archive_<year>.check.csv` compares the expected and the actual number of items
   per folder. Logs are written to `export\logs`. At the end the PST files are closed in Outlook
   (use `-KeepAttached` to keep them open).

### Contacts

A contact has no meaningful year, so contact folders are left out of the year files. Export them
separately into one file, `<prefix>_Contacts.pst`, with `-Contacts` (instead of `-Year`).
Running it again adds new contacts only; for a fresh copy of changed contacts, delete the file
and run it again.

### Skipped folders

Deleted Items, Junk Email, Sync Issues and Outbox (recognised by type, in any language) and
system folders such as PersonMetadata, Conversation Action Settings or ExternalContacts. The list
is `$SkipNames` at the top of `ArchiveExport.ps1`; more folders can be skipped with
`-SkipFolder 'Name'` or `-SkipFolder '\Inbox\Some folder'`.

### Year parameter

| `-Year` | Result |
|---|---|
| `2015` | `Archive_2015.pst` |
| `2013,2015` | `Archive_2013.pst`, `Archive_2015.pst` |
| `2013-2016` | four files, one per year |
| `2013-2016 -Combine` | `Archive_2013-2016.pst` |
| `..2015 -Combine` | `Archive_upto2015.pst` (everything up to and including 2015) |

With `-FilePrefix Mailbox` the files are called `Mailbox_<year>.pst` instead.

Use the same `-Year` value when you resume, so the same file is used.

## Primary mailbox

The same method works for the primary mailbox, but not in Cached Exchange Mode: Outlook then
shows only the cached part of the mailbox (for example the last year), and the export stops with
a message. Create a second Outlook profile without Cached Exchange Mode (Control Panel > Mail >
Show Profiles > Add), pass it with `-OutlookProfile` and use `-FilePrefix` so the files are not
mixed with those of the archive. Close Outlook first: the script then starts it in the background
with that profile and closes it at the end. (Outlook runs only once, so it cannot use another
profile while it is open with your normal one.)

```powershell
.\ArchiveInventory.ps1 -StoreName 'name@example.org' -OutlookProfile 'Online'
.\ArchiveExport.ps1 -StoreName 'name@example.org' -Year ..2026 -PlanOnly -OutlookProfile 'Online'
.\ArchiveExport.ps1 -StoreName 'name@example.org' -Year 2024-2026 -FilePrefix Mailbox -OutlookProfile 'Online'
.\ArchiveExport.ps1 -StoreName 'name@example.org' -Contacts -FilePrefix Mailbox -OutlookProfile 'Online'
```

The mailbox is in use: a backup is a snapshot. Running the same command later adds new items;
items deleted in the mailbox stay in the PST.

## Settings file

Values used on every run can be kept in `OutlookArchiveExport.settings.psd1` next to the scripts:
copy `OutlookArchiveExport.settings.example.psd1` and fill in `OutlookProfile`, `OutDir` and
`SkipFolder`. Values given on the command line override the file; `-SettingsFile` points to
another file. The settings file is listed in `.gitignore`.

## Regular maintenance

An archive keeps changing after the first export: the retention policy moves older mail from the
mailbox into the archive, and mail can also be moved there by hand. Two routine runs keep the PST
files complete. Both only add items that are missing; nothing already in a PST is copied again.
Use the same `-StoreName` and `-OutDir` (or settings file) as for the first export.

### Once a year, in mid-January: export the year the policy has completed

The archive policy moves mail older than a fixed period (here: 3 years, so on 2026-12-09 the
archive held mail up to 2023-12-08). Shortly after the turn of the year the oldest year still in
the mailbox has been moved completely. Export (or top up) that year:

```powershell
# January 2027: 2023 is now complete in the archive (Archive_2023.pst exists, so it is topped up)
.\ArchiveExport.ps1 -StoreName 'Online Archive - name@example.org' -Year 2023
# January 2028: 2024, and so on
.\ArchiveExport.ps1 -StoreName 'Online Archive - name@example.org' -Year 2024
```

The year is complete when the plan no longer warns "the archive holds mail only up to ...".
Wait a week or two after New Year's Day: the policy runs about once a week, not at midnight.
Check `Archive_<year>.check.csv` afterwards (all folders `OK`).

### Once a quarter: pick up mail moved into the archive by hand

Mail of recent years can be moved into the archive manually (for example with the Archive button
or a move rule). The policy does not do this, so those items are not in any year file yet. First
look whether there are any:

```powershell
# Years after the last complete one, up to the current year
.\ArchiveExport.ps1 -StoreName 'Online Archive - name@example.org' -Year 2024-2026 -PlanOnly
```

If the plan shows items for these years, copy them into one small combined file,
`Archive_2024-2026.pst`. Running the same command next quarter adds only the new items:

```powershell
.\ArchiveExport.ps1 -StoreName 'Online Archive - name@example.org' -Year 2024-2026 -Combine
```

After the January run the range moves on (in 2027: `-Year 2025-2027`), which starts a new combined
file. The year that has just been exported on its own now holds its manually archived items too,
so the old combined file can be deleted once the new one has been checked.

Contacts have no year: when contacts have changed, refresh `<prefix>_Contacts.pst` with
`-Contacts` (see [Contacts](#contacts)).

## Notes

- Keep the PST files on a **local disk**, not in a OneDrive folder.
- The default PST size limit is 50 GB; the plan warns if a file would come close to it.
- An archive usually receives items from the mailbox by a retention policy (for example, mail
  older than 3 years). The most recent year in the archive is therefore incomplete; the export
  warns about it, and the year can be exported again later to add the new items (see
  [Regular maintenance](#regular-maintenance)).
- Mail is personal data. Treat the PST files accordingly.

## License

MIT, see [LICENSE](LICENSE).
