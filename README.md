# Outlook Archive Export

**Save your Outlook Online Archive or mailbox to PST files, one per year, without asking an
administrator.** These PowerShell scripts use the classic Outlook you are already signed in to.
There is nothing to install, no app to register, and no Exchange admin role to request.

They are for you if:

- your mail has moved to an **Online Archive** (Exchange Online / Microsoft 365) and you want your
  own copy of it;
- your local IT staff have no Exchange admin rights, so an administrator's export is not an option;
- the archive is large, and you need an export that can be interrupted, continued and checked.

What you get:

- **One PST per year** (`Archive_2016.pst`, `Archive_2017.pst`, ...), or several years in one file,
  with the original folder structure.
- **Complete items.** They are copied the way Outlook itself copies them (Extended MAPI
  `CopyMessages`), so messages, attachments, calendar series and their exceptions keep all their
  properties.
- **A read-only source.** Nothing in the archive or mailbox is created, changed or deleted.
- **A resumable run.** After a lost connection or a restart, run the same command again: only
  missing items are copied.
- **A check at the end.** The number of items in each PST folder is compared with the source.

The first full export was an archive of about 109,000 items (14 GB, 2011-2023). The scripts have
since been used on several other mailboxes.

If you need a single PST of a small mailbox, try Outlook's own export first (File > Open & Export >
Import/Export). Before you start, make sure your organization allows you to keep a copy of your
mail.

## Example

Checking what would be exported (`-PlanOnly`), then exporting two years. The output is shortened
and the numbers are illustrative:

```text
PS> .\ArchiveExport.ps1 -StoreName 'Online Archive - name@example.org' -Year 2016-2017 -PlanOnly
[OK  ] Source: Online Archive - name@example.org
[OK  ] 100000 item(s) scanned in 300 s.

File             Items Size    Folders
----             ----- ----    -------
Archive_2016.pst  8000 1.00 GB       3
Archive_2017.pst 10000 1.20 GB       3

[OK  ] Plan only: nothing was copied.

PS> .\ArchiveExport.ps1 -StoreName 'Online Archive - name@example.org' -Year 2016-2017
[STEP] Archive_2016.pst: 8000 item(s), 1.00 GB in 3 folder(s)
[OK  ] 2016 \Calendar: 200 item(s) expected, 200 in the PST.
[OK  ] 2016 \Inbox: 6300 item(s) expected, 6300 in the PST.
[OK  ] 2016 \Sent Items: 1500 item(s) expected, 1500 in the PST.
[OK  ] Archive_2016.pst: done in 00:22:00; 3 folder(s) complete, 0 incomplete. File size 1.15 GB.
...
[OK  ] All requested years are complete (18000 item(s) copied in this run).
```

The result of a full export: the archive with one PST per year (the early years combined in one
file), the primary mailbox, the contacts, and a check file for each PST:

![Export folder in File Explorer with one PST and one check file per year](docs/images/export-folder.png)

## Requirements

- Windows with **classic Outlook** (Microsoft 365 Apps or Outlook 2016 or later) and a configured
  mail profile. New Outlook does not support automation.
- **Windows PowerShell 5.1** (built into Windows 10/11) or **PowerShell 7**. No modules are
  needed; a small C# helper for Extended MAPI is compiled at run time with `Add-Type`.
- PowerShell must have the **same bitness as Office** (normally 64-bit). The scripts check this.
- PST files must be allowed in your organization (`ArchiveInventory.ps1` shows the relevant
  policies).
- Enough free space on a **local disk** (not a OneDrive folder); the plan shows the size.

## Quick start

1. Download the scripts: **Code > Download ZIP** on the GitHub page, then extract the ZIP to a
   local folder. (Or use `git clone`.)
2. Open classic Outlook and wait until your archive appears in the folder pane.
3. Open PowerShell **as a normal user**, not as Administrator, and go to the extracted folder.
   Allow the downloaded scripts to run:

   ```powershell
   Set-ExecutionPolicy -Scope CurrentUser RemoteSigned
   Get-ChildItem -Recurse *.ps1 | Unblock-File
   ```

4. See what is in the archive. This only reads; it also lists the store names of your profile:

   ```powershell
   .\ArchiveInventory.ps1
   ```

5. Plan the export. This shows the items and size per PST file and copies nothing:

   ```powershell
   .\ArchiveExport.ps1 -StoreName 'Online Archive - name@example.org' -Year 2012-2023 -PlanOnly
   ```

6. Export one small year first and look at the result, then export the rest:

   ```powershell
   # One year
   .\ArchiveExport.ps1 -StoreName 'Online Archive - name@example.org' -Year 2012
   # One file per year
   .\ArchiveExport.ps1 -StoreName 'Online Archive - name@example.org' -Year 2013-2023
   ```

The PST files are written to the `export` folder next to the scripts; `-OutDir` sets another one.
To look inside a PST, open it in Outlook with File > Open & Export > Open Outlook Data File.

Replace `Online Archive - name@example.org` with the store name shown in Outlook's folder pane and
in the output of `ArchiveInventory.ps1`. If your profile contains several archives (shared
mailboxes), give the full name of yours.

## Scripts

| Script | What it does |
|---|---|
| `ArchiveInventory.ps1` | Read-only check before an export: lists the stores of the Outlook profile, counts items and size per folder and per year, checks PST policies, free disk space, saving as `.msg` and (with `-TestPst`) creating a PST. |
| `ArchiveExport.ps1` | The export: one PST per year, or several years in one PST. Resumable. |
| `tools/ExportPilot.ps1` | Small pilot: copies one folder and a few recurring series into a test PST. Useful to check that Extended MAPI works in a new environment. |

## How the export works

1. **Plan.** The archive's folder tree is read with `Folder.GetTable` (items are not opened;
   about 5 minutes per 100,000 items). Each item gets its year:
   - mail and other items: **sent date**; if it is missing or implausible (before 1990, or more
     than a day after the received date) the received date, then the creation date;
   - calendar items: **start date**; a **recurring series** goes into every year from its first
     to its last occurrence (a series without an end: up to the current year). In a combined PST
     a series is stored once.
2. **Target.** `export\Archive_<year>.pst` (Unicode PST), opened in Outlook as
   `Online Archive <year>`, with the archive's folder structure.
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

The same run also writes the contacts to a table, `<prefix>_Contacts.csv`, which can be read
without Outlook:

- One row per contact, with the contact folder in the `Folder` column. A contact group is one row
  with `Group` in the `Type` column and its members in the `Members` column.
- Internal Exchange addresses of colleagues are replaced by their normal e-mail addresses. If the
  address book no longer knows an address, it is kept as it is (`/o=...`) and the script says so.
- The table is written anew in every run and shows the contacts as they are now, so do not edit
  it in place.
- The PST remains the complete copy: pictures, attachments, the formatting of notes and some
  rarely used fields are not in the table.

To see phone numbers correctly in Excel, do not double-click the file: Excel then drops the `+` and
leading zeros. Use **Data > From Text/CSV** in an empty workbook and choose **Do not detect data
types**. The file is UTF-8 and uses the list separator of your Windows regional settings (a
semicolon in many countries). The column names are those of Outlook's own CSV export; a program that
expects commas, such as Google Contacts, may need the separator changed first.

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
mixed with those of the archive. Close Outlook first: the script then starts it minimized with
that profile and closes it at the end, unless you have opened its window. (Outlook runs only once, so it cannot use another
profile while it is open with your normal one. If it is open, the script uses the open profile and
stops if the mailbox is cached there.)

An online archive is never cached, so for the archive any profile that shows it will do, and
`-OutlookProfile` is not needed.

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

Contacts have no year: when contacts have changed, refresh `<prefix>_Contacts.pst` and
`<prefix>_Contacts.csv` with `-Contacts` (see [Contacts](#contacts)).

## Viewing the PST files without Outlook

Outlook opens the PST files directly (File > Open & Export > Open Outlook Data File). To read and
search them without Outlook, try [STViewer](https://github.com/RandyAybar/STViewer), a free
open-source viewer for Windows, macOS and Linux. It searches all the archives you add at once,
including the text of attachments, so it works well with one PST per year.

- The installers are not signed, so Windows SmartScreen shows a warning.
- The search index contains the text of your mail. On Windows it is stored in
  `%LOCALAPPDATA%\STViewer`; protect it like the PST files.

STViewer is a separate project and is not connected with these scripts.

## Troubleshooting

| Problem | What to do |
|---|---|
| "Call was rejected by callee (0x80010001)" or "Outlook did not accept the connection" | Outlook is still starting, busy, or waiting for an answer in a window. The scripts try again for up to 3 minutes (versions before 1.2.3 stopped at once). If it still fails, open Outlook, wait until it has loaded, close its message windows, and run the same command again. |
| "cannot be loaded" or "is not digitally signed" | Run the two commands in step 3 of [Quick start](#quick-start). If it still fails, `Get-ExecutionPolicy -List` shows whether your organization sets the policy (`MachinePolicy` or `UserPolicy`); you cannot override that yourself. |
| "Outlook could not be reached (0x80080005)" | PowerShell is running as Administrator. Open it normally. |
| "classic Outlook is needed" | Only New Outlook is installed, or classic Outlook is not set up. |
| "Extended MAPI needs the same bitness" | Use 64-bit PowerShell with 64-bit Office, and 32-bit with 32-bit. |
| "matches 0 stores" | Copy the exact store name from the output of `ArchiveInventory.ps1`. If the store is missing from the list in the message, it belongs to another Outlook profile: close Outlook and name that profile with `-OutlookProfile`. |
| "is opened in Cached Exchange Mode" | See [Primary mailbox](#primary-mailbox). |
| "Outlook denied access to the contact data" | Outlook protects addresses from other programs when Windows reports no up-to-date antivirus program. Check the antivirus status, or answer the question in Outlook with Allow, and run the same command again. Only the contacts table (CSV) is affected, not the PST. |
| The run stopped, or some folders are incomplete | Run the same command again. Only missing items are copied. |

For anything else, [open an issue](https://github.com/kalustov/outlook-archive-export/issues) with
the error message. Remove names and addresses from logs before you post them.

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
