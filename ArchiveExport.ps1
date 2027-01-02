#Requires -Version 5.1
<#
.SYNOPSIS
    Exports the Exchange Online archive (Online Archive) into one PST file per year, with the
    same folder structure, copying items the way Outlook itself copies them.

.DESCRIPTION
    How it works:
      1. Plan (classic Outlook, COM): the folder tree of the archive is read with Folder.GetTable,
         items are not opened. Each item gets its year(s):
           - mail and other items: sent date; if it is missing or implausible (before 1990 or more
             than a day after the received date), the received date; then the creation date;
           - calendar items: start date; a recurring series goes into every year from its first to
             its last occurrence (a series without an end: up to the current year).
         Deleted Items, Junk Email, Sync Issues, PersonMetadata and other system folders are
         skipped (see $SkipNames below and -SkipFolder).
      2. Target: <OutDir>\Archive_<year>.pst (Unicode), opened in Outlook as "Online Archive <year>",
         with the archive's folder structure for the folders that have items of that year.
      3. Copy (Extended MAPI, IMAPIFolder::CopyMessages, in a separate MAPI session on the same
         Outlook profile): the archive is opened read-only; nothing in it is created, changed or
         deleted. Items are copied in batches.
      4. Resume: before copying a folder, the script reads which items are already in the PST
         (by PR_SEARCH_KEY, which a copy keeps) and copies only the missing ones. An interrupted run
         (Ctrl+C, network, sleep) is continued by running the same command again; a year that is not
         complete in the archive yet (items still in the mailbox) can be topped up later the same way.
      5. Check: items per folder in the PST are compared with the plan (Archive_<year>.check.csv).
         Unless -KeepAttached is given, the PSTs are closed in Outlook at the end.

.PARAMETER StoreName
    Display name of the archive store, e.g. 'Online Archive - name@example.org' (must match exactly
    one store; wildcards allowed).

.PARAMETER Year
    Year(s) to export: 2015, or 2013,2014, or 2013-2016, or ..2015 (everything up to and including
    2015). Combinations are allowed. Each year goes into its own PST unless -Combine is given.

.PARAMETER Contacts
    Export the contact folders instead of the years: all contacts in one file,
    <FilePrefix>_Contacts.pst, with the folder structure. -Year is not used. Without -Contacts,
    contact folders are left out of the year files, since a contact has no meaningful year.
    Running it again adds new contacts only; a contact changed later keeps its old version in the
    PST, so for a fresh copy delete <FilePrefix>_Contacts.pst and run it again.
    The contacts are also written to a table, <FilePrefix>_Contacts.csv, which can be read without
    Outlook. It is written anew in every run and shows the contacts as they are now. The PST is the
    complete copy: pictures, attachments, formatting and rarely used fields are not in the table.

.PARAMETER Combine
    Put all requested years into one PST: Archive_<first>-<last>.pst, or Archive_upto<year>.pst
    for ..<year>. A recurring series that falls into several of these years is copied once. Run
    the same command again to continue or top up; use the same -Year value so the same file is used.

.PARAMETER OutDir
    Folder for the PST files and logs. Default: 'export' next to the script. Use a local folder,
    not a OneDrive folder.

.PARAMETER SkipFolder
    Additional folders to skip: a folder name or a path from the root ('\Inbox\Spam'), wildcards
    allowed. A skipped folder is skipped with its subfolders.

.PARAMETER BatchSize
    Items per CopyMessages call. Default: 100.

.PARAMETER MaxRetries
    Attempts per folder and year after errors (connection problems). Default: 3.

.PARAMETER PlanOnly
    Read the archive and show per year how many items and how much data would be exported, and
    which folders are skipped; copy nothing.

.PARAMETER FilePrefix
    First part of the file names: <FilePrefix>_<year>.pst, .check.csv, .nokey.txt. Default:
    'Archive'. Use for example 'Mailbox' when exporting the primary mailbox, so its files are not
    mixed with those of the archive. The PST is shown in Outlook as "Online Archive <year>" for
    'Archive' and as "<FilePrefix> <year>" otherwise.

.PARAMETER OutlookProfile
    Outlook profile to use, e.g. a profile without Cached Exchange Mode for the primary mailbox.
    If Outlook is not running, the script starts it minimized with this profile and closes it
    again at the end, unless its window was opened in the meantime. If Outlook is already running with another profile, that profile is used
    and a warning is shown: Outlook runs only once and cannot switch profiles. Any profile that
    shows the archive will do for an online archive. Default: OutlookProfile in the settings
    file, otherwise the running or default profile.

.PARAMETER SettingsFile
    Settings file with default values for -OutlookProfile, -OutDir and -SkipFolder. Default:
    OutlookArchiveExport.settings.psd1 next to the script, if it exists (it is optional; see
    OutlookArchiveExport.settings.example.psd1). Values given on the command line override it.

.PARAMETER AllowSleep
    Let Windows go to sleep while the script runs. By default the script keeps the computer awake
    until it ends (the display can still turn off). Closing the lid or pressing the sleep button
    still puts the computer to sleep.

.PARAMETER KeepAttached
    Leave the PST files open in Outlook at the end.

.EXAMPLE
    .\ArchiveExport.ps1 -StoreName 'Online Archive - name@example.org' -Year 2012-2022 -PlanOnly
.EXAMPLE
    .\ArchiveExport.ps1 -StoreName 'Online Archive - name@example.org' -Year 2013
.EXAMPLE
    .\ArchiveExport.ps1 -StoreName 'Online Archive - name@example.org' -Year 2014-2016
.EXAMPLE
    .\ArchiveExport.ps1 -StoreName 'Online Archive - name@example.org' -Year ..2015 -Combine
    Everything up to and including 2015 in one file, Archive_upto2015.pst.
.EXAMPLE
    .\ArchiveExport.ps1 -StoreName 'name@example.org' -Contacts -FilePrefix Mailbox
    All contact folders of the mailbox in one file, Mailbox_Contacts.pst, and as a table,
    Mailbox_Contacts.csv.
.EXAMPLE
    .\ArchiveExport.ps1 -StoreName 'name@example.org' -Year 2024-2026 -FilePrefix Mailbox -OutlookProfile 'Online'
    The primary mailbox through a profile without Cached Exchange Mode; close Outlook first, or
    start it with that profile.
.EXAMPLE
    .\ArchiveExport.ps1 -StoreName 'name@example.org' -Year 2024-2026 -FilePrefix Mailbox
    The primary mailbox, from an Outlook profile without Cached Exchange Mode: Mailbox_2024.pst ...

.NOTES
    Version 1.3.0. Run in a normal PowerShell window (not as Administrator) with the same bitness
    as Office (normally 64-bit). If Outlook is not running, it is started in the background. The
    script keeps Windows from sleeping, but not from closing the lid; if it is interrupted, run the
    same command again.

    Requirements:
      - Windows with classic Outlook (Microsoft 365 Apps / Outlook 2016 or later) and a configured
        mail profile; New Outlook does not support automation.
      - Windows PowerShell 5.1 (built into Windows 10/11) or PowerShell 7. No modules are needed:
        the Extended MAPI helper is compiled at run time with Add-Type.
      - PowerShell must have the same bitness as Office (normally 64-bit). Do not use
        "Windows PowerShell (x86)" with 64-bit Office.
      - No admin rights; the script works with the permissions of the signed-in Outlook user.
      - If scripts are blocked: Set-ExecutionPolicy -Scope CurrentUser RemoteSigned, and for a
        downloaded file: Unblock-File .\ArchiveExport.ps1
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$StoreName,
    [string[]]$Year = @(),
    [switch]$Contacts,
    [switch]$Combine,
    [string]$OutDir,
    [string[]]$SkipFolder = @(),
    [ValidateRange(1, 1000)][int]$BatchSize = 100,
    [ValidateRange(1, 20)][int]$MaxRetries = 3,
    [switch]$PlanOnly,
    [switch]$KeepAttached,
    [switch]$AllowSleep,
    [string]$OutlookProfile,
    [string]$SettingsFile,
    [ValidatePattern('^[A-Za-z0-9_\-]+$')][string]$FilePrefix = 'Archive'
)

Set-StrictMode -Version Latest
$script:Bound = @($PSBoundParameters.Keys)
$ErrorActionPreference = 'Stop'

$script:Version = '1.3.0'
# -NoTypeInformation is needed in Windows PowerShell 5.1 and obsolete in PowerShell 7
$script:CsvArgs = @{}
if ($PSVersionTable.PSVersion.Major -lt 6) { $script:CsvArgs['NoTypeInformation'] = $true }
$script:ScriptDir = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
$script:Inv = [System.Globalization.CultureInfo]::InvariantCulture
$script:LogFile = $null
$script:KeepAwakeWarned = $false

# Folders skipped by name (at any level, with their subfolders). Default folders (Deleted Items,
# Junk Email, Sync Issues, Outbox) are also recognised by type, in any language.
$SkipNames = @(
    'Deleted Items', 'Junk Email', 'Sync Issues', 'Conflicts', 'Local Failures', 'Server Failures',
    'Outbox', 'PersonMetadata', 'Conversation Action Settings', 'Quick Step Settings', 'RSS Feeds',
    'Yammer Root', 'ExternalContacts', 'Social Activity Notifications', 'Recipient Cache',
    'Companies', 'Organizational Contacts', 'GAL Contacts', 'Recoverable Items',
    'Suggested Contacts', 'Birthdays', 'Files'
)

# MAPI properties read through Folder.GetTable (date values in UTC)
$A = '{00062002-0000-0000-C000-000000000046}'   # PSETID_Appointment
$script:Tag = [ordered]@{
    Id        = 'http://schemas.microsoft.com/mapi/proptag/0x66700102'   # PR_LONGTERM_ENTRYID_FROM_TABLE
    Key       = 'http://schemas.microsoft.com/mapi/proptag/0x300B0102'   # PR_SEARCH_KEY (kept by a copy)
    Class     = 'http://schemas.microsoft.com/mapi/proptag/0x001A001F'   # PR_MESSAGE_CLASS
    Size      = 'http://schemas.microsoft.com/mapi/proptag/0x0E080003'   # PR_MESSAGE_SIZE
    Sent      = 'http://schemas.microsoft.com/mapi/proptag/0x00390040'   # PR_CLIENT_SUBMIT_TIME
    Received  = 'http://schemas.microsoft.com/mapi/proptag/0x0E060040'   # PR_MESSAGE_DELIVERY_TIME
    Created   = 'http://schemas.microsoft.com/mapi/proptag/0x30070040'   # PR_CREATION_TIME
    Start     = 'http://schemas.microsoft.com/mapi/proptag/0x00600040'   # PR_START_DATE
    Recurring = "http://schemas.microsoft.com/mapi/id/$A/0x8223000B"     # PidLidRecurring
    ClipStart = "http://schemas.microsoft.com/mapi/id/$A/0x82350040"     # PidLidClipStart (first occurrence)
    ClipEnd   = "http://schemas.microsoft.com/mapi/id/$A/0x82360040"     # PidLidClipEnd (last occurrence)
}
$script:FolderTypeForAdd = @{ 0 = 6; 1 = 9; 2 = 10; 3 = 13; 4 = 11; 5 = 12 }   # DefaultItemType -> OlDefaultFolders for Folders.Add
$script:ItemTypeNames = @{ 0 = 'Mail'; 1 = 'Calendar'; 2 = 'Contacts'; 3 = 'Tasks'; 4 = 'Journal'; 5 = 'Notes' }

# Columns of the contacts table (-Contacts) and the Outlook property of each. The names are those of
# Outlook's own CSV export, so other programs recognise them. Folder, Type, Display Name, the e-mail
# columns, Members and Notes are added in ConvertTo-ContactRow.
$script:ContactColumns = [ordered]@{
    'Title' = 'Title'; 'First Name' = 'FirstName'; 'Middle Name' = 'MiddleName'
    'Last Name' = 'LastName'; 'Suffix' = 'Suffix'; 'Nickname' = 'NickName'
    'Company' = 'CompanyName'; 'Department' = 'Department'; 'Job Title' = 'JobTitle'
    'Office Location' = 'OfficeLocation'
    'Mobile Phone' = 'MobileTelephoneNumber'; 'Business Phone' = 'BusinessTelephoneNumber'
    'Business Phone 2' = 'Business2TelephoneNumber'; 'Home Phone' = 'HomeTelephoneNumber'
    'Home Phone 2' = 'Home2TelephoneNumber'; 'Other Phone' = 'OtherTelephoneNumber'
    'Primary Phone' = 'PrimaryTelephoneNumber'; 'Company Main Phone' = 'CompanyMainTelephoneNumber'
    'Business Fax' = 'BusinessFaxNumber'; 'Home Fax' = 'HomeFaxNumber'; 'Other Fax' = 'OtherFaxNumber'
    "Assistant's Phone" = 'AssistantTelephoneNumber'; 'Callback' = 'CallbackTelephoneNumber'
    'Car Phone' = 'CarTelephoneNumber'; 'Radio Phone' = 'RadioTelephoneNumber'; 'Pager' = 'PagerNumber'
    'ISDN' = 'ISDNNumber'; 'Telex' = 'TelexNumber'; 'TTY/TDD Phone' = 'TTYTDDTelephoneNumber'
    'IM Address' = 'IMAddress'; 'Web Page' = 'WebPage'
    'Business Street' = 'BusinessAddressStreet'; 'Business City' = 'BusinessAddressCity'
    'Business State' = 'BusinessAddressState'; 'Business Postal Code' = 'BusinessAddressPostalCode'
    'Business Country/Region' = 'BusinessAddressCountry'
    'Business Address PO Box' = 'BusinessAddressPostOfficeBox'
    'Home Street' = 'HomeAddressStreet'; 'Home City' = 'HomeAddressCity'
    'Home State' = 'HomeAddressState'; 'Home Postal Code' = 'HomeAddressPostalCode'
    'Home Country/Region' = 'HomeAddressCountry'; 'Home Address PO Box' = 'HomeAddressPostOfficeBox'
    'Other Street' = 'OtherAddressStreet'; 'Other City' = 'OtherAddressCity'
    'Other State' = 'OtherAddressState'; 'Other Postal Code' = 'OtherAddressPostalCode'
    'Other Country/Region' = 'OtherAddressCountry'; 'Other Address PO Box' = 'OtherAddressPostOfficeBox'
    'Birthday' = 'Birthday'; 'Anniversary' = 'Anniversary'; 'Spouse' = 'Spouse'; 'Children' = 'Children'
    "Manager's Name" = 'ManagerName'; "Assistant's Name" = 'AssistantName'; 'Profession' = 'Profession'
    'Hobby' = 'Hobby'; 'Categories' = 'Categories'
    'User 1' = 'User1'; 'User 2' = 'User2'; 'User 3' = 'User3'; 'User 4' = 'User4'
    'Last Modified' = 'LastModificationTime'
}

$mapiSource = @'
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;

namespace ArchiveExport
{
    public class MapiException : Exception
    {
        public MapiException(string message, int hr) : base(message) { HResult = hr; }
    }

    public sealed class MapiSession : IDisposable
    {
        [DllImport("mapi32.dll")] static extern int MAPIInitialize(IntPtr lpMapiInit);
        [DllImport("mapi32.dll")] static extern void MAPIUninitialize();
        [DllImport("mapi32.dll", CharSet = CharSet.Ansi)]
        static extern int MAPILogonEx(UIntPtr ulUIParam, string lpszProfileName, string lpszPassword, uint flFlags, out IntPtr lppSession);

        [UnmanagedFunctionPointer(CallingConvention.StdCall)] delegate uint ReleaseFn(IntPtr self);
        [UnmanagedFunctionPointer(CallingConvention.StdCall)] delegate int OpenMsgStoreFn(IntPtr self, UIntPtr ui, uint cb, IntPtr eid, IntPtr iid, uint flags, out IntPtr store);
        [UnmanagedFunctionPointer(CallingConvention.StdCall)] delegate int LogoffFn(IntPtr self, UIntPtr ui, uint flags, uint reserved);
        [UnmanagedFunctionPointer(CallingConvention.StdCall)] delegate int OpenEntryFn(IntPtr self, uint cb, IntPtr eid, IntPtr iid, uint flags, out uint objType, out IntPtr unk);
        [UnmanagedFunctionPointer(CallingConvention.StdCall)] delegate int CopyMessagesFn(IntPtr self, IntPtr list, IntPtr iid, IntPtr dest, UIntPtr ui, IntPtr progress, uint flags);
        [UnmanagedFunctionPointer(CallingConvention.StdCall)] delegate int GetContentsTableFn(IntPtr self, uint flags, out IntPtr table);
        [UnmanagedFunctionPointer(CallingConvention.StdCall)] delegate int GetRowCountFn(IntPtr self, uint flags, out uint count);

        const uint MAPI_NEW_SESSION = 0x2, MAPI_EXTENDED = 0x20, MAPI_USE_DEFAULT = 0x40, MAPI_NO_MAIL = 0x8000;
        const uint MDB_NO_DIALOG = 0x1, MDB_WRITE = 0x4, MAPI_BEST_ACCESS = 0x10, MDB_NO_MAIL = 0x80;
        const uint MAPI_MODIFY = 0x1, MAPI_FOLDER = 3;
        public const int MAPI_W_PARTIAL_COMPLETION = 0x00040680;

        // slots: IMAPISession 5 OpenMsgStore, 17 Logoff; IMsgStore 17 OpenEntry;
        // IMAPIContainer 14 GetContentsTable; IMAPIFolder 20 CopyMessages; IMAPITable 9 GetRowCount
        IntPtr session = IntPtr.Zero;
        bool initialized = false;
        readonly List<IntPtr> objects = new List<IntPtr>();

        static T Fn<T>(IntPtr obj, int slot) where T : class
        {
            IntPtr vtbl = Marshal.ReadIntPtr(obj);
            IntPtr p = Marshal.ReadIntPtr(vtbl, slot * IntPtr.Size);
            return (T)(object)Marshal.GetDelegateForFunctionPointer(p, typeof(T));
        }

        static void Check(int hr, string what)
        {
            if (hr < 0) throw new MapiException(string.Format("{0} failed: 0x{1:X8}", what, hr), hr);
        }

        static void Release(IntPtr obj)
        {
            if (obj != IntPtr.Zero) { try { Fn<ReleaseFn>(obj, 2)(obj); } catch { } }
        }

        public static MapiSession Logon(string profile)
        {
            var s = new MapiSession();
            IntPtr init = Marshal.AllocHGlobal(8);
            try
            {
                Marshal.WriteInt32(init, 0, 0);   // MAPI_INIT_VERSION
                Marshal.WriteInt32(init, 4, 1);   // MAPI_MULTITHREAD_NOTIFICATIONS
                Check(MAPIInitialize(init), "MAPIInitialize");
            }
            finally { Marshal.FreeHGlobal(init); }
            s.initialized = true;
            uint flags = MAPI_EXTENDED | MAPI_NEW_SESSION | MAPI_NO_MAIL;
            if (string.IsNullOrEmpty(profile)) { flags |= MAPI_USE_DEFAULT; profile = null; }
            IntPtr ses;
            int hr = MAPILogonEx(UIntPtr.Zero, profile, null, flags, out ses);
            if (hr < 0) { s.Dispose(); Check(hr, "MAPILogonEx"); }
            s.session = ses;
            return s;
        }

        public IntPtr OpenStore(byte[] storeEntryId, bool write)
        {
            uint flags = MDB_NO_DIALOG | MDB_NO_MAIL | (write ? (MDB_WRITE | MAPI_BEST_ACCESS) : 0);
            IntPtr eid = Marshal.AllocHGlobal(storeEntryId.Length);
            try
            {
                Marshal.Copy(storeEntryId, 0, eid, storeEntryId.Length);
                IntPtr store;
                Check(Fn<OpenMsgStoreFn>(session, 5)(session, UIntPtr.Zero, (uint)storeEntryId.Length, eid, IntPtr.Zero, flags, out store), "OpenMsgStore");
                objects.Add(store);
                return store;
            }
            finally { Marshal.FreeHGlobal(eid); }
        }

        public IntPtr OpenFolder(IntPtr store, byte[] folderEntryId, bool write)
        {
            IntPtr eid = Marshal.AllocHGlobal(folderEntryId.Length);
            try
            {
                Marshal.Copy(folderEntryId, 0, eid, folderEntryId.Length);
                uint objType; IntPtr unk;
                Check(Fn<OpenEntryFn>(store, 17)(store, (uint)folderEntryId.Length, eid, IntPtr.Zero, write ? MAPI_MODIFY : 0, out objType, out unk), "OpenEntry (folder)");
                objects.Add(unk);
                if (objType != MAPI_FOLDER) throw new MapiException("OpenEntry returned an object that is not a folder (type " + objType + ")", -2147467262);
                return unk;
            }
            finally { Marshal.FreeHGlobal(eid); }
        }

        // Copies the messages (EntryIDs) from one folder to another. Returns 0, or
        // MAPI_W_PARTIAL_COMPLETION if some messages could not be copied.
        public int CopyMessages(IntPtr source, IntPtr destination, byte[][] entryIds)
        {
            int n = entryIds.Length, ps = IntPtr.Size;
            if (n == 0) return 0;
            var buffers = new List<IntPtr>();
            IntPtr bins = Marshal.AllocHGlobal(n * 2 * ps);   // SBinary[] { ULONG cb; LPBYTE lpb }
            IntPtr list = Marshal.AllocHGlobal(2 * ps);       // ENTRYLIST { ULONG cValues; SBinary* lpbin }
            try
            {
                for (int i = 0; i < n; i++)
                {
                    IntPtr b = Marshal.AllocHGlobal(entryIds[i].Length);
                    buffers.Add(b);
                    Marshal.Copy(entryIds[i], 0, b, entryIds[i].Length);
                    Marshal.WriteInt32(bins, i * 2 * ps, entryIds[i].Length);
                    Marshal.WriteIntPtr(bins, i * 2 * ps + ps, b);
                }
                Marshal.WriteInt32(list, 0, n);
                Marshal.WriteIntPtr(list, ps, bins);
                int hr = Fn<CopyMessagesFn>(source, 20)(source, list, IntPtr.Zero, destination, UIntPtr.Zero, IntPtr.Zero, 0);
                Check(hr, "CopyMessages");
                return hr;
            }
            finally
            {
                foreach (IntPtr b in buffers) Marshal.FreeHGlobal(b);
                Marshal.FreeHGlobal(bins);
                Marshal.FreeHGlobal(list);
            }
        }

        public uint CountItems(IntPtr folder)
        {
            IntPtr table;
            Check(Fn<GetContentsTableFn>(folder, 14)(folder, 0, out table), "GetContentsTable");
            try
            {
                uint count;
                Check(Fn<GetRowCountFn>(table, 9)(table, 0, out count), "GetRowCount");
                return count;
            }
            finally { Release(table); }
        }

        public void Dispose()
        {
            for (int i = objects.Count - 1; i >= 0; i--) Release(objects[i]);
            objects.Clear();
            if (session != IntPtr.Zero)
            {
                try { Fn<LogoffFn>(session, 17)(session, UIntPtr.Zero, 0, 0); } catch { }
                Release(session);
                session = IntPtr.Zero;
            }
            if (initialized) { try { MAPIUninitialize(); } catch { } initialized = false; }
        }
    }
}
'@

# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------
function Write-Log {
    param([string]$Message, [ValidateSet('INFO', 'OK', 'WARN', 'FAIL', 'STEP')][string]$Level = 'INFO', [switch]$FileOnly)
    $line = '[{0,-4}] {1}' -f $Level, $Message
    if (-not $FileOnly) {
        $color = switch ($Level) { 'OK' { 'Green' } 'WARN' { 'Yellow' } 'FAIL' { 'Red' } 'STEP' { 'Cyan' } default { 'Gray' } }
        Write-Host $line -ForegroundColor $color
    }
    if ($script:LogFile) {
        try { Add-Content -LiteralPath $script:LogFile -Value ('{0} {1}' -f (Get-Date).ToString('yyyy-MM-dd HH:mm:ss', $script:Inv), $line) -Encoding UTF8 } catch { }
    }
}

function Clear-ComObject {
    param($Object)
    if ($null -ne $Object -and [System.Runtime.InteropServices.Marshal]::IsComObject($Object)) {
        try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($Object) } catch { }
    }
}

function ConvertFrom-Hex {
    param([string]$Hex)
    $bytes = New-Object byte[] ($Hex.Length / 2)
    for ($i = 0; $i -lt $bytes.Length; $i++) { $bytes[$i] = [Convert]::ToByte($Hex.Substring(2 * $i, 2), 16) }
    return , $bytes
}

function ConvertTo-HexString {
    param($Value)
    if ($null -eq $Value -or $Value -is [System.DBNull]) { return '' }
    if ($Value -is [byte[]]) { return [System.BitConverter]::ToString($Value).Replace('-', '') }
    return ([string]$Value).ToUpperInvariant()
}

function ConvertFrom-TableDate {
    # Table values of PT_SYSTIME properties are UTC; 4501-01-01 (and later) means "no date".
    param($Value)
    if ($null -eq $Value -or $Value -is [System.DBNull]) { return $null }
    try { $d = [datetime]$Value } catch { return $null }
    if ($d.Year -lt 1980 -or $d.Year -ge 4500) { return $null }
    return [datetime]::SpecifyKind($d, [System.DateTimeKind]::Utc).ToLocalTime()
}

function Get-ShortHash {
    param([string]$Text)
    $sha = [System.Security.Cryptography.SHA1]::Create()
    try { return [System.BitConverter]::ToString($sha.ComputeHash([System.Text.Encoding]::ASCII.GetBytes($Text))).Replace('-', '').Substring(0, 20) }
    finally { $sha.Dispose() }
}

function Format-Size {
    param([double]$Bytes)
    if ($Bytes -ge 1GB) { return ('{0:N2} GB' -f ($Bytes / 1GB)) }
    if ($Bytes -ge 1MB) { return ('{0:N1} MB' -f ($Bytes / 1MB)) }
    return ('{0:N0} KB' -f ($Bytes / 1KB))
}

function Get-InnerException {
    param($ErrorRecord)
    $ex = $ErrorRecord.Exception
    while ($null -ne $ex.InnerException) { $ex = $ex.InnerException }
    return $ex
}

function Get-MapiHint {
    param([int]$HResult)
    switch ($HResult) {
        -2147221231 { 'MAPI_E_LOGON_FAILED: the profile could not be opened in a second MAPI session.' }
        -2147221233 { 'MAPI_E_NOT_FOUND.' }
        -2147221239 { 'MAPI_E_NO_ACCESS.' }
        -2147221219 { 'MAPI_E_FAILONEPROVIDER: Exchange or the PST provider failed to start.' }
        -2147221227 { 'MAPI_E_NETWORK_ERROR: connection to Exchange lost.' }
        -2147221225 { 'MAPI_E_END_OF_SESSION: the MAPI session was closed.' }
        -2147221246 { 'MAPI_E_NOT_ENOUGH_DISK.' }
        -2147221164 { 'Class not registered: Outlook is probably not the default mail program, or Office bitness differs from PowerShell.' }
        default { '' }
    }
}

function Expand-Years {
    param([string[]]$Spec)
    $set = New-Object 'System.Collections.Generic.SortedSet[int]'
    $script:OpenStart = $false
    foreach ($s in $Spec) {
        foreach ($p in ([string]$s).Split(',')) {
            $t = $p.Trim()
            if (-not $t) { continue }
            if ($t -match '^\.\.\s*(\d{4})$') {
                $script:OpenStart = $true
                foreach ($y in 1980..([int]$Matches[1])) { [void]$set.Add($y) }
            } elseif ($t -match '^(\d{4})\s*-\s*(\d{4})$') {
                $a = [int]$Matches[1]; $b = [int]$Matches[2]
                if ($b -lt $a) { throw ("-Year '{0}': the range ends before it starts." -f $t) }
                foreach ($y in $a..$b) { [void]$set.Add($y) }
            } elseif ($t -match '^\d{4}$') { [void]$set.Add([int]$t) }
            else { throw ("-Year '{0}' is not valid (use 2015, 2013,2014, 2013-2016 or ..2015)." -f $t) }
        }
    }
    foreach ($y in $set) { if ($y -lt 1980 -or $y -gt (Get-Date).Year) { throw ("-Year {0} is outside 1980..{1}." -f $y, (Get-Date).Year) } }
    return @($set)
}

function Get-Targets {
    # One target PST per year, or one for all years with -Combine.
    param([int[]]$Years)
    if ($Combine) {
        $first = $Years[0]; $last = $Years[$Years.Count - 1]
        $label = if ($script:OpenStart) { 'upto{0}' -f $last }
        elseif ($first -eq $last) { [string]$first }
        elseif (($last - $first + 1) -eq $Years.Count) { '{0}-{1}' -f $first, $last }
        else { $Years -join '_' }
        $set = @{}; foreach ($y in $Years) { $set[$y] = $true }
        return @([pscustomobject]@{ Label = $label; Years = $set; MaxYear = $last })
    }
    return @(foreach ($y in $Years) { [pscustomobject]@{ Label = [string]$y; Years = @{ $y = $true }; MaxYear = $y } })
}

function Select-TargetItems {
    # Items with at least one year of the target (each item once, also a series spanning several years).
    param($Items, [hashtable]$Set)
    $out = New-Object System.Collections.Generic.List[object]
    foreach ($it in $Items) { foreach ($y in $it.Years) { if ($Set.ContainsKey($y)) { $out.Add($it); break } } }
    return , $out.ToArray()
}

function Set-KeepAwake {
    # Asks Windows not to sleep while this script runs (SetThreadExecutionState). The request is
    # renewed with every batch and released at the end; if the script stops in any other way,
    # Windows drops it together with the process. The display may still turn off.
    param([bool]$On)
    if ($AllowSleep) { return }
    try {
        if (-not ('ArchiveExport.Power' -as [type])) {
            Add-Type -Namespace ArchiveExport -Name Power -MemberDefinition '[DllImport("kernel32.dll")] public static extern uint SetThreadExecutionState(uint esFlags);'
        }
        $ES_CONTINUOUS = [uint32]2147483648        # 0x80000000
        $ES_SYSTEM_REQUIRED = [uint32]1             # 0x00000001; ES_DISPLAY_REQUIRED is not used
        $flags = if ($On) { [uint32]($ES_CONTINUOUS -bor $ES_SYSTEM_REQUIRED) } else { $ES_CONTINUOUS }
        if ([ArchiveExport.Power]::SetThreadExecutionState($flags) -eq 0) { throw 'SetThreadExecutionState failed' }
    } catch {
        if (-not $script:KeepAwakeWarned) {
            $script:KeepAwakeWarned = $true
            Write-Log ('The computer could not be kept awake ({0}); keep it from sleeping yourself.' -f $_.Exception.Message) 'WARN'
        }
    }
}

function Test-Bitness {
    $platform = $null
    foreach ($p in @(
            @('HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration', 'Platform'),
            @('HKLM:\SOFTWARE\Microsoft\Office\16.0\Outlook', 'Bitness'),
            @('HKLM:\SOFTWARE\WOW6432Node\Microsoft\Office\16.0\Outlook', 'Bitness'))) {
        try { $v = [string](Get-ItemProperty -LiteralPath $p[0] -ErrorAction Stop).($p[1]); if ($v) { $platform = $v; break } } catch { }
    }
    $psX64 = [Environment]::Is64BitProcess
    if ($null -ne $platform -and (($platform -match '64') -ne $psX64)) {
        throw ('Office is {0} but this PowerShell is {1}-bit. Extended MAPI needs the same bitness.' -f $platform, $(if ($psX64) { 64 } else { 32 }))
    }
}

# ---------------------------------------------------------------------------
# Outlook (COM)
# ---------------------------------------------------------------------------
function Get-OutlookProfiles {
    $key = 'HKCU:\Software\Microsoft\Office\16.0\Outlook\Profiles'
    if (-not (Test-Path -LiteralPath $key)) { return @() }
    return @(Get-ChildItem -LiteralPath $key -ErrorAction SilentlyContinue | ForEach-Object { $_.PSChildName })
}

function Test-OutlookBusy {
    # True if Outlook rejected the call because it is starting or busy: RPC_E_CALL_REJECTED (0x80010001)
    # or RPC_E_SERVERCALL_RETRYLATER (0x8001010A). The same call can succeed a little later.
    param($ErrorRecord)
    for ($ex = $ErrorRecord.Exception; $null -ne $ex; $ex = $ex.InnerException) {
        if (@(-2147418111, -2147417846) -contains $ex.HResult -or $ex.Message -match '80010001|8001010A') { return $true }
    }
    return $false
}

function Get-OutlookProperty {
    # Reads a property of an Outlook object. PowerShell turns an error in $object.Property into $null,
    # so a rejected call would go unnoticed; InvokeMember passes the error on.
    param($Object, [string]$Name)
    return , $Object.GetType().InvokeMember($Name, [System.Reflection.BindingFlags]::GetProperty, $null, $Object, $null)
}

function Invoke-OutlookCall {
    # Runs a call to Outlook and repeats it while Outlook rejects it as busy, until $Watch reaches the
    # limit. Other errors are passed on at once. A call that hangs is not interrupted.
    param([scriptblock]$Call, [System.Diagnostics.Stopwatch]$Watch, [int]$LimitSeconds = 180, [int]$PauseSeconds = 3)
    $told = $false
    while ($true) {
        try { return (& $Call) }
        catch {
            if (-not (Test-OutlookBusy $_)) { throw }
            if ($Watch.Elapsed.TotalSeconds -ge $LimitSeconds) {
                throw ('Outlook did not accept the connection within {0} seconds (0x80010001): it is still starting, busy or waiting for an answer in a window. Open Outlook, wait until it has loaded, close its message windows and run the same command again.' -f $LimitSeconds)
            }
            if (-not $told) { Write-Log ('Outlook is starting or busy; trying again for up to {0} seconds. If Outlook shows a window with a question, answer it.' -f $LimitSeconds) 'INFO'; $told = $true }
            Start-Sleep -Seconds $PauseSeconds
        }
    }
}

function Get-OutlookPath {
    # Full path of classic OUTLOOK.EXE, or '' if it is not registered.
    foreach ($root in @('HKCU:', 'HKLM:')) {
        $key = Join-Path $root 'SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\OUTLOOK.EXE'
        try { $exe = ([string](Get-Item -LiteralPath $key -ErrorAction Stop).GetValue('')).Trim('"') } catch { $exe = '' }
        if ($exe -and (Test-Path -LiteralPath $exe)) { return $exe }
    }
    return ''
}

function Start-OutlookProfile {
    # Starts Outlook minimized with a profile and waits for its window. NameSpace.Logon is not enough:
    # it is ignored if Outlook, once started, has already opened the default profile.
    param([string]$Path, [string]$ProfileName, [System.Diagnostics.Stopwatch]$Watch, [int]$LimitSeconds = 120)
    Start-Process -FilePath $Path -ArgumentList ('/profile "{0}"' -f $ProfileName) -WindowStyle Minimized
    while ($Watch.Elapsed.TotalSeconds -lt $LimitSeconds) {
        Start-Sleep -Seconds 2
        if (@(Get-Process -Name 'OUTLOOK' -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowHandle -ne [IntPtr]::Zero }).Count) { return }
    }
}

function Connect-Outlook {
    # Connects to Outlook. If Outlook is not running, it is started in the background with -OutlookProfile
    # (or the default profile). If it is already running, its profile is used, even if -OutlookProfile
    # names another one: Outlook runs only once and cannot switch profiles. An online archive is the same
    # in every profile; for the primary mailbox the caller checks Cached Exchange Mode.
    param([string]$ProfileName)
    Write-Log 'Connecting to Outlook ...' 'STEP'
    $running = @(Get-Process -Name 'OUTLOOK' -ErrorAction SilentlyContinue).Count -gt 0
    if ($ProfileName -and -not $running) {
        $profiles = @(Get-OutlookProfiles)
        if ($profiles.Count -gt 0 -and $profiles -notcontains $ProfileName) {
            throw ("Outlook profile '{0}' does not exist. Profiles: {1}" -f $ProfileName, ($profiles -join ', '))
        }
    }
    if (-not $running) {
        Write-Log ('Outlook is not running; starting it in the background or minimized with {0} (this can take a minute) ...' -f $(if ($ProfileName) { 'profile "{0}"' -f $ProfileName } else { 'the default profile' })) 'INFO'
    }
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    $exe = if ($ProfileName -and -not $running) { Get-OutlookPath } else { '' }
    if ($exe) { Start-OutlookProfile -Path $exe -ProfileName $ProfileName -Watch $watch }
    try { $app = Invoke-OutlookCall -Watch $watch -Call { New-Object -ComObject Outlook.Application } }
    catch {
        if ($_.Exception.Message -match '80080005') { throw 'Outlook could not be reached (0x80080005): start PowerShell normally, not as Administrator.' }
        if ($_.Exception.Message -match '80040154') { throw 'Outlook COM is not available (0x80040154): classic Outlook is needed.' }
        throw
    }
    $ns = Invoke-OutlookCall -Watch $watch -Call { $app.GetNamespace('MAPI') }
    if ($ProfileName -and -not $running -and -not $exe) {
        Invoke-OutlookCall -Watch $watch -Call { $ns.Logon($ProfileName, [Type]::Missing, $false, $true) }
    } else {
        # Opens the default profile if none is open yet. Logon without a profile name can ask for one.
        Invoke-OutlookCall -Watch $watch -Call {
            try { Clear-ComObject ($ns.GetDefaultFolder(6)) } catch { if (Test-OutlookBusy $_) { throw } }
        }
    }
    $current = [string](Invoke-OutlookCall -Watch $watch -Call { Get-OutlookProperty $ns 'CurrentProfileName' })
    Invoke-OutlookCall -Watch $watch -Call { Clear-ComObject (Get-OutlookProperty $ns 'Stores') }   # the mailbox list is ready, too
    if ($exe) {
        # Keep the window minimized; Disconnect-Outlook closes Outlook only if it still is.
        $explorers = $null; $window = $null
        try { $explorers = $app.Explorers; $window = $explorers.Item(1); $window.WindowState = 1 } catch { }
        finally { Clear-ComObject $window; Clear-ComObject $explorers }
    }
    if ($ProfileName -and $current -ne $ProfileName) {
        Write-Log ('Outlook is running with profile "{0}", not "{1}"; profile "{0}" is used. This does not matter for an online archive.' -f $current, $ProfileName) 'WARN'
    }
    Write-Log ('Outlook {0}, profile "{1}"{2}.' -f $app.Version, $current, $(if ($running) { '' } else { ', started by this script' })) 'OK'
    return @{ App = $app; Ns = $ns; Started = (-not $running); Profile = $current; Window = [bool]$exe }
}

function Get-ProfileHint {
    # For "store not found": the profile in use and the other Outlook profiles.
    param([string]$Current)
    $other = @(Get-OutlookProfiles | Where-Object { $_ -ne $Current })
    $text = 'Outlook profile in use: "{0}".' -f $Current
    if ($other.Count) { $text += ' Other profiles: {0}. To use one of them, close Outlook and give its name with -OutlookProfile.' -f ($other -join ', ') }
    return $text
}

function Test-OutlookUnused {
    # True if no Outlook window was opened or restored since this script started Outlook.
    param($Ol)
    if ([int](Get-OutlookProperty (Get-OutlookProperty $Ol.App 'Inspectors') 'Count') -gt 0) { return $false }
    $explorers = Get-OutlookProperty $Ol.App 'Explorers'
    $count = [int](Get-OutlookProperty $explorers 'Count')
    if ($count -eq 0) { return $true }
    return ($Ol.Window -and $count -eq 1 -and [int](Get-OutlookProperty ($explorers.Item(1)) 'WindowState') -eq 1)   # 1 = minimized
}

function Disconnect-Outlook {
    # Releases Outlook. Outlook started by this script is closed again unless a window of it was opened
    # or restored in the meantime, so a later normal start of Outlook uses the default profile.
    param($Ol)
    if ($null -eq $Ol) { return }
    if ($Ol.Started) {
        try {
            if (Test-OutlookUnused $Ol) {
                $Ol.App.Quit()
                Write-Log 'Outlook, started by this script, was closed.' 'INFO'
            }
        } catch { }
    }
    Clear-ComObject $Ol.Ns; Clear-ComObject $Ol.App
}

function Read-ScriptSettings {
    # OutlookArchiveExport.settings.psd1 next to the script (or -SettingsFile): OutlookProfile, OutDir,
    # SkipFolder. Values given on the command line override it. The file is optional.
    $path = if ($SettingsFile) { $SettingsFile } else { Join-Path $script:ScriptDir 'OutlookArchiveExport.settings.psd1' }
    if (-not (Test-Path -LiteralPath $path)) {
        if ($SettingsFile) { throw ('Settings file not found: {0}' -f $SettingsFile) }
        return @{}
    }
    try { $data = Import-PowerShellDataFile -LiteralPath $path }
    catch { throw ('The settings file {0} could not be read: {1}' -f $path, $_.Exception.Message) }
    foreach ($k in @($data.Keys)) {
        if (@('OutlookProfile', 'OutDir', 'SkipFolder') -notcontains $k) { Write-Log ("Unknown setting '{0}' in {1} is ignored." -f $k, (Split-Path $path -Leaf)) 'WARN' }
    }
    $data['Path'] = $path
    return $data
}

function Get-SourceStore {
    param($Ns)
    $found = @(); $names = @()
    foreach ($s in $Ns.Stores) { $names += [string]$s.DisplayName; if ([string]$s.DisplayName -like $StoreName) { $found += $s } else { Clear-ComObject $s } }
    if ($found.Count -eq 0) {
        throw ("-StoreName '{0}' matches 0 stores; it must match exactly one. Stores in this profile: {1}. {2}" -f $StoreName, ($names -join '; '), (Get-ProfileHint $script:ProfileName))
    }
    if ($found.Count -gt 1) { throw ("-StoreName '{0}' matches {1} stores; it must match exactly one." -f $StoreName, $found.Count) }
    return $found[0]
}

function Get-StoreType {
    # ExchangeStoreType (0 = primary mailbox), or -1 if it cannot be read.
    param($Store)
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    try { return [int](Invoke-OutlookCall -Watch $watch -Call { Get-OutlookProperty $Store 'ExchangeStoreType' }) } catch { return -1 }
}

function Get-ArchiveEndNote {
    # Note for a target whose last year the archive may not hold completely yet; $null if the archive
    # already holds later mail. The newest mail does not prove that the rest was moved.
    param([datetime]$Latest, [int]$MaxYear)
    if ($MaxYear -lt $Latest.Year) { return $null }
    $day = $Latest.ToString('yyyy-MM-dd', $script:Inv)
    if ($MaxYear -eq $Latest.Year -and $Latest.Month -eq 12 -and $Latest.Day -eq 31) {
        return @{ Level = 'INFO'; Text = ('the newest mail in the archive is from {0}, so {1} is probably complete or nearly so. Run the same command once more when the archive also holds mail of {2}; only missing items are copied.' -f $day, $MaxYear, ($MaxYear + 1)) }
    }
    return @{ Level = 'WARN'; Text = ('the newest mail in the archive is from {0}; later mail up to the end of {1} may still be in the mailbox. Run the same command later to add the new items (only missing items are copied).' -f $day, $MaxYear) }
}

function Test-StoreOnline {
    # Stops if the store is cached: Outlook then shows only part of it. If the mode cannot be read, this
    # stops for the primary mailbox (or an unknown store type) and warns for other stores.
    param($Store, [int]$StoreType)
    $name = [string]$Store.DisplayName
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    $cached = $null; $reason = ''
    try { $cached = [bool](Invoke-OutlookCall -Watch $watch -Call { Get-OutlookProperty $Store 'IsCachedExchange' }) }
    catch { $reason = (Get-InnerException $_).Message }
    if ($cached) {
        throw ("'{0}' is opened in Cached Exchange Mode: Outlook shows only the cached part of it (for example the last year). Close Outlook and run the script again with -OutlookProfile and the name of a profile without Cached Exchange Mode." -f $name)
    }
    if ($null -eq $cached) {
        if (@(-1, 0) -contains $StoreType) { throw ("Outlook does not say whether '{0}' is opened in Cached Exchange Mode ({1}). The export could be incomplete, so nothing was copied." -f $name, $reason) }
        Write-Log ("Outlook does not say whether '{0}' is opened in Cached Exchange Mode ({1}). An online archive is never cached; for another mailbox, check the numbers." -f $name, $reason) 'WARN'
    }
}

function Get-DefaultSkipIds {
    # EntryIDs of default folders that are always skipped, recognised by type (any language).
    param($Store)
    $ids = @{}
    foreach ($t in @(3, 4, 20, 23)) {   # Deleted Items, Outbox, Sync Issues, Junk Email
        $f = $null
        try { $f = $Store.GetDefaultFolder($t); $ids[[string]$f.EntryID] = $true } catch { } finally { Clear-ComObject $f }
    }
    return $ids
}

function Test-SkipFolder {
    param([string]$Path, [string]$Name, [string]$EntryId, [hashtable]$DefaultIds)
    if ($DefaultIds.ContainsKey($EntryId)) { return $true }
    foreach ($n in $SkipNames) { if ($Name -ieq $n) { return $true } }
    foreach ($m in $SkipFolder) {
        if ($m.StartsWith('\')) { if ($Path -like $m) { return $true } }
        elseif ($Name -like $m) { return $true }
    }
    return $false
}

function Add-TableColumns {
    param($Table)
    $Table.Columns.RemoveAll()
    $map = @{}; $i = 0
    foreach ($name in $script:Tag.Keys) {
        try { [void]$Table.Columns.Add($script:Tag[$name]); $map[$name] = $i; $i++ }
        catch {
            if (-not $script:ColumnWarned.ContainsKey($name)) {
                $script:ColumnWarned[$name] = $true
                Write-Log ('Column {0} cannot be read through a table: {1}' -f $name, $_.Exception.Message) 'WARN'
            }
        }
    }
    if (-not $map.ContainsKey('Id')) { throw 'The long-term EntryID column (PR_LONGTERM_ENTRYID_FROM_TABLE) cannot be read.' }
    return $map
}

function Get-ItemYears {
    # Returns the year(s) of one item as int[] (empty if no date is known).
    param([hashtable]$Map, [object[]]$Values, [int]$CurrentYear)
    $get = { param($n) if ($Map.ContainsKey($n)) { $Values[$Map[$n]] } else { $null } }
    $cls = [string](& $get 'Class')
    $created = ConvertFrom-TableDate (& $get 'Created')
    if ($cls -like 'IPM.Appointment*') {
        $rec = & $get 'Recurring'
        if ($null -ne $rec -and $rec -isnot [System.DBNull] -and [bool]$rec) {
            $first = ConvertFrom-TableDate (& $get 'ClipStart')
            if ($null -eq $first) { $first = ConvertFrom-TableDate (& $get 'Start') }
            if ($null -ne $first) {
                $last = ConvertFrom-TableDate (& $get 'ClipEnd')
                $lastYear = if ($null -ne $last) { $last.Year } else { $CurrentYear }
                if ($lastYear -lt $first.Year) { $lastYear = $first.Year }
                return [pscustomobject]@{ Years = [int[]]($first.Year..$lastYear); Date = $first; Mail = $false }
            }
        }
        $d = ConvertFrom-TableDate (& $get 'Start')
        if ($null -eq $d) { $d = $created }
        if ($null -eq $d) { return [pscustomobject]@{ Years = [int[]]@(); Date = $null; Mail = $false } }
        return [pscustomobject]@{ Years = [int[]]@($d.Year); Date = $d; Mail = $false }
    }
    $sent = ConvertFrom-TableDate (& $get 'Sent')
    $recv = ConvertFrom-TableDate (& $get 'Received')
    $d = $sent
    if ($null -ne $d -and ($d.Year -lt 1990 -or ($null -ne $recv -and $d -gt $recv.AddDays(1)))) { $d = $recv }
    if ($null -eq $d) { $d = $recv }
    if ($null -eq $d) { $d = $created }
    $isMail = $cls -like 'IPM.Note*'
    if ($null -eq $d) { return [pscustomobject]@{ Years = [int[]]@(); Date = $null; Mail = $isMail } }
    return [pscustomobject]@{ Years = [int[]]@($d.Year); Date = $d; Mail = $isMail }
}

function Read-SourcePlan {
    # Walks the archive and returns the folders with their items of the requested years.
    param($Store, [int[]]$Years, [bool]$ContactsMode)
    $script:ColumnWarned = @{}
    $defaultIds = Get-DefaultSkipIds -Store $Store
    $result = [pscustomobject]@{
        Folders = New-Object System.Collections.Generic.List[object]
        Skipped = New-Object System.Collections.Generic.List[object]
        ContactFolders = New-Object System.Collections.Generic.List[object]
        NoDate = 0; LatestMail = $null; Scanned = 0
    }
    $yearSet = @{}; foreach ($y in $Years) { $yearSet[$y] = $true }
    $currentYear = (Get-Date).Year
    $root = $Store.GetRootFolder()
    $stack = New-Object System.Collections.Stack
    $stack.Push(@($root, '\'))
    while ($stack.Count -gt 0) {
        $entry = $stack.Pop()
        $folder = $entry[0]; $path = $entry[1]
        try {
            $name = [string]$folder.Name
            $entryId = [string]$folder.EntryID
            if ($path -ne '\' -and (Test-SkipFolder -Path $path -Name $name -EntryId $entryId -DefaultIds $defaultIds)) {
                $n = 0; $its = $null; try { $its = $folder.Items; $n = [int]$its.Count } catch { } finally { Clear-ComObject $its }
                $result.Skipped.Add([pscustomobject]@{ Folder = $path; Items = $n })
                continue   # subfolders are skipped too
            }
            $type = 0; try { $type = [int]$folder.DefaultItemType } catch { }
            $items = New-Object System.Collections.Generic.List[object]
            Write-Progress -Activity 'Reading the source folders' -Status $path
            # Contact folders go only into the contacts file (-Contacts), everything else only into
            # the year files. Subfolders are visited in both cases.
            $isContacts = ($type -eq 2)
            $readItems = if ($ContactsMode) { $isContacts } else { -not $isContacts }
            if ($isContacts -and -not $ContactsMode) {
                $n = 0; $its = $null; try { $its = $folder.Items; $n = [int]$its.Count } catch { } finally { Clear-ComObject $its }
                $result.ContactFolders.Add([pscustomobject]@{ Folder = $path; Items = $n })
            }
            $table = $null
            if ($readItems) { try { $table = $folder.GetTable() }
            catch {
                Write-Log ('{0}: the folder could not be read ({1}); it is NOT exported.' -f $path, $_.Exception.Message) 'WARN'
                $result.Skipped.Add([pscustomobject]@{ Folder = ($path + ' (read error)'); Items = -1 })
            } }
            if ($null -ne $table) { try {
                $map = Add-TableColumns $table
                while (-not $table.EndOfTable) {
                    $row = $table.GetNextRow()
                    try { $v = $row.GetValues() } finally { Clear-ComObject $row }
                    $result.Scanned++
                    if ($ContactsMode) { $mine = [int[]]@(0) }   # contacts: no year
                    else {
                        $info = Get-ItemYears -Map $map -Values $v -CurrentYear $currentYear
                        if ($info.Years.Count -eq 0) { $result.NoDate++; continue }
                        if ($info.Mail -and ($null -eq $result.LatestMail -or $info.Date -gt $result.LatestMail)) { $result.LatestMail = $info.Date }
                        $mine = [int[]]@($info.Years | Where-Object { $yearSet.ContainsKey($_) })
                        if ($mine.Count -eq 0) { continue }
                    }
                    $size = [long]0
                    if ($map.ContainsKey('Size')) { $raw = $v[$map['Size']]; if ($null -ne $raw -and $raw -isnot [System.DBNull]) { try { $size = [long]$raw } catch { } } }
                    $key = if ($map.ContainsKey('Key')) { ConvertTo-HexString $v[$map['Key']] } else { '' }
                    $items.Add([pscustomobject]@{ Id = (ConvertTo-HexString $v[$map['Id']]); Key = $key; Years = $mine; Size = $size })
                    if ($result.Scanned % 1000 -eq 0) { Set-KeepAwake $true; Write-Progress -Activity 'Reading the source folders' -Status ('{0}: {1} items scanned in total' -f $path, $result.Scanned) }
                }
            } finally { Clear-ComObject $table } }
            $result.Folders.Add([pscustomobject]@{ Path = $path; Name = $name; EntryId = $entryId; Type = $type; Items = $items })
            $subs = $folder.Folders
            try {
                $children = @(foreach ($sub in $subs) { $sub })
                [array]::Reverse($children)
                foreach ($sub in $children) {
                    $child = if ($path -eq '\') { '\' + $sub.Name } else { $path + '\' + $sub.Name }
                    $stack.Push(@($sub, $child))
                }
            } finally { Clear-ComObject $subs }
        } finally { Clear-ComObject $folder }
    }
    Write-Progress -Activity 'Reading the source folders' -Completed
    return $result
}

# ---------------------------------------------------------------------------
# Year PST files (Outlook COM)
# ---------------------------------------------------------------------------
function Open-TargetPst {
    # Opens <OutDir>\Archive_<label>.pst in Outlook (creating it as Unicode PST if needed).
    param($Ns, $Target)
    $path = Join-Path $OutDir ('{0}_{1}.pst' -f $FilePrefix, $Target.Label)
    $store = Find-StoreByPath -Ns $Ns -Path $path
    if ($null -eq $store) {
        $Ns.AddStoreEx($path, 2)   # 2 = olStoreUnicode
        $store = Find-StoreByPath -Ns $Ns -Path $path
        if ($null -eq $store) { throw ('{0} did not appear in the Outlook profile.' -f $path) }
    }
    $root = $store.GetRootFolder()
    try { $label = '{0} {1}' -f $(if ($FilePrefix -eq 'Archive') { 'Online Archive' } else { $FilePrefix }), $Target.Label; if ([string]$root.Name -ne $label) { $root.Name = $label } } finally { Clear-ComObject $root }
    return [pscustomobject]@{ Label = $Target.Label; Path = $path; StoreId = [string]$store.StoreID; Store = $store; Folders = @{} }
}

function Test-PstPolicy {
    # Stops with an explanation if a group policy forbids creating or filling PST files.
    foreach ($root in @('HKCU:\Software\Policies\Microsoft\Office\16.0\Outlook', 'HKLM:\SOFTWARE\Policies\Microsoft\Office\16.0\Outlook')) {
        foreach ($sub in @('', '\PST')) {
            $props = $null
            try { $props = Get-ItemProperty -LiteralPath ($root + $sub) -ErrorAction Stop } catch { continue }
            foreach ($name in @('DisablePST', 'PSTDisableGrow')) {
                $v = $props.PSObject.Properties[$name]
                if ($null -ne $v -and [string]$v.Value -ne '0') {
                    throw ('A group policy forbids PST files on this computer ({0}{1}\{2} = {3}); ask IT, the export cannot write PST files here.' -f $root, $sub, $name, $v.Value)
                }
            }
        }
    }
}

function Find-StoreByPath {
    param($Ns, [string]$Path)
    $hit = $null
    foreach ($s in $Ns.Stores) {
        $fp = ''; try { $fp = [string]$s.FilePath } catch { }
        if ($null -eq $hit -and $fp -and $fp -ieq $Path) { $hit = $s } else { Clear-ComObject $s }
    }
    return $hit
}

function Get-PstFolder {
    # Returns the EntryID of the PST folder for a source path, creating missing folders.
    param($Pst, [string]$Path, [hashtable]$TypeByPath)
    if ($Pst.Folders.ContainsKey($Path)) { return $Pst.Folders[$Path] }
    $current = $Pst.Store.GetRootFolder()
    $sofar = ''
    foreach ($part in @($Path.Trim('\').Split('\') | Where-Object { $_ })) {
        $sofar = $sofar + '\' + $part
        $folders = $current.Folders
        $next = $null
        try { $next = $folders.Item($part) } catch { $next = $null }
        if ($null -eq $next) {
            $t = 0; if ($TypeByPath.ContainsKey($sofar)) { $t = $TypeByPath[$sofar] }
            $olType = if ($script:FolderTypeForAdd.ContainsKey($t)) { $script:FolderTypeForAdd[$t] } else { 6 }
            $next = $folders.Add($part, $olType)
        }
        Clear-ComObject $folders
        Clear-ComObject $current
        $current = $next
    }
    $id = [string]$current.EntryID
    Clear-ComObject $current
    $Pst.Folders[$Path] = $id
    return $id
}

function Get-PstKeys {
    # Search keys of the items already in a PST folder: key -> count.
    param($Ns, [string]$FolderId, [string]$StoreId)
    $map = @{}
    $f = $Ns.GetFolderFromID($FolderId, $StoreId)
    try {
        $table = $f.GetTable()
        try {
            $table.Columns.RemoveAll()
            [void]$table.Columns.Add($script:Tag['Key'])
            while (-not $table.EndOfTable) {
                $row = $table.GetNextRow()
                try { $k = ConvertTo-HexString ($row.GetValues()[0]) } finally { Clear-ComObject $row }
                if ($k) { if ($map.ContainsKey($k)) { $map[$k]++ } else { $map[$k] = 1 } }
            }
        } finally { Clear-ComObject $table }
    } finally { Clear-ComObject $f }
    return $map
}

# ---------------------------------------------------------------------------
# Contacts table (CSV, Outlook COM)
# ---------------------------------------------------------------------------
function Get-ContactText {
    # A property of a contact as text; '' if it is empty or this kind of item does not have it.
    # Stops if Outlook denies the access, so that a table without addresses is not taken for complete.
    param($Object, [string]$Name)
    try { $v = Get-OutlookProperty $Object $Name }
    catch {
        if (Test-OutlookBusy $_) { throw }
        $hr = (Get-InnerException $_).HResult
        # E_ABORT, E_ACCESSDENIED
        if (@(-2147467260, -2147024891) -contains $hr) {
            throw 'Outlook denied access to the contact data (Outlook Options > Trust Center > Programmatic Access). This happens when Windows reports no up-to-date antivirus program or the question in Outlook was answered with Deny.'
        }
        # unknown member (two COM codes and the .NET one): not a field of this kind of item
        if (@(-2147352570, -2147352573, -2146233069) -notcontains $hr) { $script:ContactStats.Unread++ }
        return ''
    }
    if ($null -eq $v -or $v -is [System.DBNull]) { return '' }
    if ($v -is [datetime]) {
        if ($v.Year -ge 4500) { return '' }   # 4501-01-01 = no date
        $format = if ($Name -eq 'LastModificationTime') { 'yyyy-MM-dd HH:mm:ss' } else { 'yyyy-MM-dd' }
        return $v.ToString($format, $script:Inv)
    }
    return ([string]$v).Trim()
}

function Get-EntrySmtp {
    # SMTP address of an address book entry (person or distribution list), or ''.
    param($Entry)
    if ($null -eq $Entry) { return '' }
    foreach ($method in @('GetExchangeUser', 'GetExchangeDistributionList')) {
        $x = $null
        try { $x = $Entry.$method(); if ($null -ne $x) { $smtp = [string]$x.PrimarySmtpAddress; if ($smtp) { return $smtp } } }
        catch { if (Test-OutlookBusy $_) { throw } } finally { Clear-ComObject $x }
    }
    $pa = $null
    try { $pa = $Entry.PropertyAccessor; return [string]$pa.GetProperty('http://schemas.microsoft.com/mapi/proptag/0x39FE001F') }   # PR_SMTP_ADDRESS
    catch { if (Test-OutlookBusy $_) { throw }; return '' } finally { Clear-ComObject $pa }
}

function Resolve-SmtpAddress {
    # Turns an internal Exchange address (/o=.../cn=...) into the SMTP address; other addresses are
    # returned as they are. $OriginalName is the text stored with the contact, often the SMTP address.
    # An address that cannot be resolved (for example of a former colleague) is kept and counted.
    param($Ns, [string]$Address, [string]$EntryId, [string]$OriginalName)
    if ($Address -notmatch '^/o=') { return $Address }
    $cache = $script:ContactStats.Smtp
    if ($cache.ContainsKey($Address)) { return $cache[$Address] }
    $smtp = ''
    if ($EntryId) {
        $entry = $null
        try { $entry = $Ns.GetAddressEntryFromID($EntryId); $smtp = Get-EntrySmtp $entry }
        catch { if (Test-OutlookBusy $_) { throw } } finally { Clear-ComObject $entry }
    }
    if (-not $smtp) {
        # A lookup in the address book; the recipient object exists only in memory.
        $recipient = $null; $entry = $null
        try { $recipient = $Ns.CreateRecipient($Address); if ($recipient.Resolve()) { $entry = $recipient.AddressEntry; $smtp = Get-EntrySmtp $entry } }
        catch { if (Test-OutlookBusy $_) { throw } } finally { Clear-ComObject $entry; Clear-ComObject $recipient }
    }
    if (-not $smtp -and $OriginalName -match '[^\s<>()"'';,]+@[^\s<>()"'';,]+') { $smtp = $Matches[0] }
    if (-not $smtp) { $script:ContactStats.Unresolved++; $smtp = $Address }
    $cache[$Address] = $smtp
    return $smtp
}

function Get-GroupMembers {
    # Members of a contact group as 'Name <address>; Name <address>'.
    param($Ns, $Group)
    $count = [int](Get-OutlookProperty $Group 'MemberCount')
    $list = @(for ($i = 1; $i -le $count; $i++) {
        $member = $null; $entry = $null
        try {
            $member = $Group.GetMember($i)
            $name = Get-ContactText $member 'Name'
            $address = Get-ContactText $member 'Address'
            if ($address -match '^/o=') {
                try { $entry = Get-OutlookProperty $member 'AddressEntry' } catch { if (Test-OutlookBusy $_) { throw } }
                $smtp = Get-EntrySmtp $entry
                $address = if ($smtp) { $smtp } else { Resolve-SmtpAddress -Ns $Ns -Address $address -EntryId '' -OriginalName $name }
            }
            if (-not $address -or $name -eq $address) { $name + $(if (-not $name) { $address }) } else { '{0} <{1}>' -f $name, $address }
        } finally { Clear-ComObject $entry; Clear-ComObject $member }
    })
    return ($list -join '; ')
}

function ConvertTo-ContactRow {
    # One contact or contact group as a row of the table. The item is only read, never saved.
    param($Ns, $Item, [string]$FolderPath)
    $class = [int](Get-OutlookProperty $Item 'Class')   # 40 = contact, 69 = contact group
    $row = [ordered]@{ 'Folder' = $FolderPath }
    $row['Type'] = switch ($class) { 40 { 'Contact' } 69 { 'Group' } default { Get-ContactText $Item 'MessageClass' } }
    $name = ''
    foreach ($p in @('FullName', 'DLName', 'FileAs', 'CompanyName', 'Subject')) { if (-not $name) { $name = Get-ContactText $Item $p } }
    $row['Display Name'] = $name
    foreach ($i in 1..3) {
        $title = if ($i -eq 1) { 'E-mail' } else { 'E-mail {0}' -f $i }
        $address = Get-ContactText $Item ('Email{0}Address' -f $i)
        if ($address -match '^/o=') {
            $original = ''; $pa = $null
            try {
                # PidLidEmail<n>OriginalDisplayName
                $pa = $Item.PropertyAccessor
                $original = [string]$pa.GetProperty('http://schemas.microsoft.com/mapi/id/{00062004-0000-0000-C000-000000000046}/' + @('8084001F', '8094001F', '80A4001F')[$i - 1])
            } catch { if (Test-OutlookBusy $_) { throw } } finally { Clear-ComObject $pa }
            $address = Resolve-SmtpAddress -Ns $Ns -Address $address -EntryId (Get-ContactText $Item ('Email{0}EntryID' -f $i)) -OriginalName $original
        }
        $row["$title Address"] = $address
        $row["$title Display Name"] = Get-ContactText $Item ('Email{0}DisplayName' -f $i)
    }
    foreach ($column in $script:ContactColumns.Keys) { $row[$column] = Get-ContactText $Item $script:ContactColumns[$column] }
    $row['Members'] = if ($class -eq 69) { Get-GroupMembers -Ns $Ns -Group $Item } else { '' }
    $row['Notes'] = Get-ContactText $Item 'Body'
    return [pscustomobject]$row
}

function Export-ContactTable {
    # Writes the contacts of the plan to a CSV file, replacing the one of an earlier run. Returns
    # $true if every contact is in it. The list separator is that of Windows, as Excel expects.
    param($Ns, $Folders, [string]$Path)
    $script:ContactStats = @{ Smtp = @{}; Unresolved = 0; Unread = 0 }
    $file = Split-Path $Path -Leaf
    $total = 0; foreach ($f in $Folders) { $total += $f.Items.Count }
    Write-Log ('{0}: reading {1} contact(s) ...' -f $file, $total) 'STEP'
    $rows = New-Object System.Collections.Generic.List[object]
    $failed = 0; $n = 0
    foreach ($f in $Folders) {
        $mine = New-Object System.Collections.Generic.List[object]
        foreach ($it in $f.Items) {
            $n++
            Write-Progress -Activity 'Writing the contacts table' -Status ('{0} of {1}' -f $n, $total) -PercentComplete ([int](100 * $n / $total))
            $item = $null
            $watch = [System.Diagnostics.Stopwatch]::StartNew()
            try {
                $item = Invoke-OutlookCall -Watch $watch -Call { $Ns.GetItemFromID($it.Id, $script:SourceStoreId) }
                $mine.Add((Invoke-OutlookCall -Watch $watch -Call { ConvertTo-ContactRow -Ns $Ns -Item $item -FolderPath $f.Path }))
            } catch {
                $message = (Get-InnerException $_).Message
                if ($message -like 'Outlook denied access*') { throw }
                $failed++
                Write-Log ('{0}: a contact in {1} could not be read: {2}' -f $file, $f.Path, $message) 'WARN'
            } finally { Clear-ComObject $item }
        }
        foreach ($r in @($mine | Sort-Object -Property 'Display Name')) { $rows.Add($r) }
    }
    Write-Progress -Activity 'Writing the contacts table' -Completed
    if ($rows.Count -eq 0) { throw 'no contact could be read' }
    # Written to a temporary file first: an earlier table stays as it is if this fails.
    $temp = $Path + '.tmp'
    $enc = if ($PSVersionTable.PSVersion.Major -ge 6) { 'utf8BOM' } else { 'UTF8' }
    try {
        $rows | Export-Csv -LiteralPath $temp -Encoding $enc -UseCulture @script:CsvArgs
        try { Move-Item -LiteralPath $temp -Destination $Path -Force }
        catch { throw ('the file could not be replaced; close it if it is open in Excel ({0})' -f $_.Exception.Message) }
    } finally { if (Test-Path -LiteralPath $temp) { Remove-Item -LiteralPath $temp } }
    if ($script:ContactStats.Unresolved) { Write-Log ('{0}: {1} internal Exchange address(es) have no SMTP address in the address book any more and are kept as they are (/o=...).' -f $file, $script:ContactStats.Unresolved) 'WARN' }
    if ($script:ContactStats.Unread) { Write-Log ('{0}: {1} field(s) could not be read and are empty in the table.' -f $file, $script:ContactStats.Unread) 'WARN' }
    Write-Log ('{0}: {1} of {2} contact(s) written.' -f $file, $rows.Count, $total) $(if ($failed) { 'WARN' } else { 'OK' })
    return ($failed -eq 0)
}

# ---------------------------------------------------------------------------
# MAPI copy
# ---------------------------------------------------------------------------
function Reset-Mapi {
    if ($null -ne $script:Mapi) { try { $script:Mapi.Dispose() } catch { } }
    $script:Mapi = $null
    $script:MapiStores = @{}
    $script:MapiFolders = @{}
    $script:Mapi = [ArchiveExport.MapiSession]::Logon($script:ProfileName)
}

function Get-MapiFolder {
    param([string]$StoreId, [string]$FolderId, [bool]$Write)
    if ($script:MapiFolders.ContainsKey($FolderId)) { return $script:MapiFolders[$FolderId] }
    if (-not $script:MapiStores.ContainsKey($StoreId)) { $script:MapiStores[$StoreId] = $script:Mapi.OpenStore((ConvertFrom-Hex $StoreId), $Write) }
    $f = $script:Mapi.OpenFolder($script:MapiStores[$StoreId], (ConvertFrom-Hex $FolderId), $Write)
    $script:MapiFolders[$FolderId] = $f
    return $f
}

function Get-MissingItems {
    # Items of the plan that are not in the PST folder yet (by search key; items without a search key
    # by the journal of copied EntryIDs).
    param([object[]]$Items, [hashtable]$PstKeys, [hashtable]$Journal, [hashtable]$Done)
    $left = @{}; foreach ($k in $PstKeys.Keys) { $left[$k] = $PstKeys[$k] }
    $missing = New-Object System.Collections.Generic.List[object]
    foreach ($it in $Items) {
        if ($Done.ContainsKey($it.Id)) {
            # copied completely in this run; also consume its search key
            if ($it.Key -and $left.ContainsKey($it.Key) -and $left[$it.Key] -gt 0) { $left[$it.Key]-- }
        } elseif ($it.Key) {
            if ($left.ContainsKey($it.Key) -and $left[$it.Key] -gt 0) { $left[$it.Key]-- } else { $missing.Add($it) }
        } elseif (-not $Journal.ContainsKey((Get-ShortHash $it.Id))) { $missing.Add($it) }
    }
    return , $missing.ToArray()
}

function Copy-FolderYear {
    # Copies the items of one source folder and one year into the year PST; returns the number of
    # items still missing afterwards.
    param($Ns, $Folder, [object[]]$Items, $Pst, [hashtable]$TypeByPath, [hashtable]$Journal, [string]$JournalFile, [hashtable]$Counter)
    $dstId = Get-PstFolder -Pst $Pst -Path $Folder.Path -TypeByPath $TypeByPath
    # Items of batches that were copied completely in this run. What is already in the PST is read
    # through Outlook, which may show the newest items of our own MAPI session with a delay; this
    # set prevents copying them twice on a retry.
    $done = @{}
    $firstMissing = $null
    $attempt = 0
    while ($true) {
        $keys = Get-PstKeys -Ns $Ns -FolderId $dstId -StoreId $Pst.StoreId
        $todo = Get-MissingItems -Items $Items -PstKeys $keys -Journal $Journal -Done $done
        if ($null -eq $firstMissing) { $firstMissing = $todo.Count }
        if ($todo.Count -eq 0) { $Counter.Copied += $firstMissing; return 0 }
        if ($attempt -ge $MaxRetries) {
            Write-Log ('{0} {1}: {2} item(s) could not be copied after {3} attempts.' -f $Pst.Label, $Folder.Path, $todo.Count, $MaxRetries) 'WARN'
            $Counter.Copied += ($firstMissing - $todo.Count)
            return $todo.Count
        }
        $attempt++
        if ($attempt -gt 1) { Write-Log ('{0} {1}: attempt {2}, {3} item(s) left.' -f $Pst.Label, $Folder.Path, $attempt, $todo.Count) 'INFO' }
        $hadPartial = $false
        try {
            $src = Get-MapiFolder -StoreId $script:SourceStoreId -FolderId $Folder.EntryId -Write $false
            $dst = Get-MapiFolder -StoreId $Pst.StoreId -FolderId $dstId -Write $true
            # Items with a search key first, then those without (journaled batch by batch).
            $groups = @(@($todo | Where-Object { $_.Key }), @($todo | Where-Object { -not $_.Key }))
            for ($g = 0; $g -lt 2; $g++) {
                $list = $groups[$g]
                for ($i = 0; $i -lt $list.Count; $i += $BatchSize) {
                    $chunk = @($list[$i..([Math]::Min($i + $BatchSize, $list.Count) - 1)])
                    $bin = New-Object 'byte[][]' $chunk.Count
                    for ($j = 0; $j -lt $chunk.Count; $j++) { $bin[$j] = ConvertFrom-Hex $chunk[$j].Id }
                    Set-KeepAwake $true
                    $hr = $script:Mapi.CopyMessages($src, $dst, $bin)
                    if ($hr -ne 0) { $hadPartial = $true; Write-Log ('{0} {1}: a batch reported partial completion (0x{2:X8}); missing items are retried.' -f $Pst.Label, $Folder.Path, $hr) 'WARN' -FileOnly }
                    else { foreach ($c in $chunk) { $done[$c.Id] = $true } }
                    if ($g -eq 1) {
                        $lines = @($chunk | ForEach-Object { $h = Get-ShortHash $_.Id; $Journal[$h] = $true; $h })
                        Add-Content -LiteralPath $JournalFile -Value $lines -Encoding ASCII
                    }
                    $Counter.Done += $chunk.Count
                    $Counter.Bytes += ($chunk | Measure-Object Size -Sum).Sum
                    $elapsed = $Counter.Watch.Elapsed.TotalSeconds
                    $rate = if ($elapsed -gt 0) { $Counter.Done / $elapsed } else { 0 }
                    # remaining time by data volume: small items are copied much faster than mail with attachments
                    $byteRate = if ($elapsed -gt 0) { $Counter.Bytes / $elapsed } else { 0 }
                    $eta = if ($byteRate -gt 0) { [TimeSpan]::FromSeconds([Math]::Max([double]0, [double]$Counter.TotalBytes - [double]$Counter.Bytes) / $byteRate) } else { [TimeSpan]::Zero }
                    Write-Progress -Activity ('Copying {0} to {1}' -f $Folder.Path, (Split-Path $Pst.Path -Leaf)) `
                        -Status ('{0} of {1} item(s), {2}, {3:N1} items/s, about {4:hh\:mm} left' -f $Counter.Done, $Counter.Total, (Format-Size $Counter.Bytes), $rate, $eta) `
                        -PercentComplete ([int](100 * [Math]::Min($Counter.Done, $Counter.Total) / [Math]::Max($Counter.Total, 1)))
                }
            }
            if ($hadPartial) { Start-Sleep -Seconds 5 }   # let Outlook see the new items before they are checked
        } catch {
            $ex = Get-InnerException $_
            $hint = Get-MapiHint $ex.HResult
            Write-Log ('{0} {1}: {2}{3}' -f $Pst.Label, $Folder.Path, $ex.Message, $(if ($hint) { "  $hint" } else { '' })) 'WARN'
            if ($attempt -lt $MaxRetries) {
                $delay = [int](10 * [Math]::Pow(3, $attempt - 1))
                Write-Log ('Reconnecting in {0} s ...' -f $delay) 'INFO'
                Start-Sleep -Seconds $delay
                try { Reset-Mapi } catch { Write-Log ('MAPI logon failed: {0}' -f (Get-InnerException $_).Message) 'WARN' }
            }
        }
    }
}

# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
$ol = $null
$script:Mapi = $null
$pstList = @()
$exitCode = 0
try {
    if ($Contacts) {
        if (@($Year).Count -gt 0 -or $Combine) { throw '-Contacts exports all contacts into one file; do not combine it with -Year or -Combine.' }
        $years = @(0)
        $targets = @([pscustomobject]@{ Label = 'Contacts'; Years = @{ 0 = $true }; MaxYear = 0 })
    } else {
        if (@($Year).Count -eq 0) { throw 'Give -Year (for example -Year 2015, 2013-2016 or ..2015), or -Contacts for the contact folders.' }
        $years = @(Expand-Years $Year)
        $targets = @(Get-Targets -Years $years)
    }
    $settings = Read-ScriptSettings
    if ($script:Bound -notcontains 'OutlookProfile' -and $settings['OutlookProfile']) { $OutlookProfile = [string]$settings['OutlookProfile'] }
    if ($script:Bound -notcontains 'OutDir' -and $settings['OutDir']) { $OutDir = [string]$settings['OutDir'] }
    if ($settings['SkipFolder']) { $SkipFolder = @(@($settings['SkipFolder']) | ForEach-Object { [string]$_ } | Where-Object { $_ }) + @($SkipFolder) }
    if (-not $OutDir) { $OutDir = Join-Path $script:ScriptDir 'export' }
    $OutDir = [Environment]::ExpandEnvironmentVariables($OutDir)
    foreach ($d in @($OutDir, (Join-Path $OutDir 'logs'))) { if (-not (Test-Path -LiteralPath $d)) { [void](New-Item -ItemType Directory -Path $d) } }
    $OutDir = (Resolve-Path -LiteralPath $OutDir).Path
    $script:LogFile = Join-Path (Join-Path $OutDir 'logs') ('export_{0}.log' -f (Get-Date).ToString('yyyyMMdd-HHmmss', $script:Inv))
    $what = if ($Contacts) { '-Contacts' } else { '-Year {0}{1}' -f ($Year -join ','), $(if ($Combine) { ' -Combine' } else { '' }) }
    Write-Log ('ArchiveExport {0}, PowerShell {1}, {2}, output {3}' -f $script:Version, $PSVersionTable.PSVersion, $what, $OutDir) 'STEP'
    if ($settings['Path']) { Write-Log ('Settings: {0}' -f $settings['Path']) 'INFO' }
    if ($Host.Name -match 'ISE') { Write-Log 'Running in PowerShell ISE: the progress bar is not shown there; a normal PowerShell window is recommended.' 'WARN' }
    $script:KeepAwakeWarned = $false
    Set-KeepAwake $true
    if (-not $AllowSleep -and -not $script:KeepAwakeWarned) { Write-Log 'The computer is kept awake until the script ends (the display can turn off; -AllowSleep turns this off).' 'INFO' }
    if ($OutDir -match 'OneDrive') { Write-Log 'The output folder seems to be in OneDrive; PST files should be kept on a local disk.' 'WARN' }
    if (-not $PlanOnly) {
        Test-Bitness
        if (-not ('ArchiveExport.MapiSession' -as [type])) { Add-Type -TypeDefinition $mapiSource -Language CSharp }
    }

    $ol = Connect-Outlook -ProfileName $OutlookProfile
    $ns = $ol.Ns
    $script:ProfileName = $ol.Profile
    $srcStore = Get-SourceStore -Ns $ns
    $script:SourceStoreId = [string]$srcStore.StoreID
    $storeType = Get-StoreType $srcStore
    $script:IsPrimary = ($storeType -eq 0)
    Write-Log ('Source: {0}{1}' -f $srcStore.DisplayName, $(if ($script:IsPrimary) { ' (primary mailbox)' } else { '' })) 'OK'
    Test-StoreOnline -Store $srcStore -StoreType $storeType

    # ---- Plan ----
    Write-Log ('Reading {0} (items are not opened; about 5 minutes for 100,000 items) ...' -f $(if ($script:IsPrimary) { 'the mailbox' } else { 'the archive' })) 'STEP'
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $plan = Read-SourcePlan -Store $srcStore -Years $years -ContactsMode ([bool]$Contacts)
    Clear-ComObject $srcStore
    Write-Log ('{0} item(s) scanned in {1:N0} s.' -f $plan.Scanned, $sw.Elapsed.TotalSeconds) 'OK'
    foreach ($s in $plan.Skipped) { Write-Log ('Skipped: {0} ({1} item(s), with subfolders)' -f $s.Folder, $s.Items) 'INFO' }
    foreach ($c in $plan.ContactFolders) { Write-Log ('Contacts: {0} ({1} item(s)) is not split by year; export it with -Contacts.' -f $c.Folder, $c.Items) 'INFO' }
    if ($plan.NoDate -gt 0) { Write-Log ('{0} item(s) have no date at all and are not exported.' -f $plan.NoDate) 'WARN' }

    $typeByPath = @{}; foreach ($f in $plan.Folders) { $typeByPath[$f.Path] = $f.Type }
    $summary = foreach ($t in $targets) {
        $n = 0; $bytes = [long]0; $folders = 0
        foreach ($f in $plan.Folders) {
            $mine = Select-TargetItems -Items $f.Items -Set $t.Years
            if ($mine.Count) { $folders++; $n += $mine.Count; $bytes += [long](($mine | Measure-Object Size -Sum).Sum) }
        }
        [pscustomobject]@{ File = ('{0}_{1}.pst' -f $FilePrefix, $t.Label); Items = $n; Size = (Format-Size $bytes); Bytes = $bytes; Folders = $folders; Target = $t }
    }
    $summary = @($summary)
    Write-Host ''
    $summaryText = ($summary | Select-Object File, Items, Size, Folders | Format-Table -AutoSize | Out-String).TrimEnd()
    Write-Host $summaryText
    Write-Log $summaryText 'INFO' -FileOnly
    Write-Host ''
    if ($script:IsPrimary) {
        foreach ($t in $targets) {
            if ($t.MaxYear -ge (Get-Date).Year) { Write-Log ('{0}_{1}.pst: the mailbox is in use; mail that arrives later is added by running the same command again (only missing items are copied).' -f $FilePrefix, $t.Label) 'INFO' }
        }
    } elseif ($null -ne $plan.LatestMail) {
        $latest = $plan.LatestMail
        foreach ($t in $targets) {
            $note = Get-ArchiveEndNote -Latest $latest -MaxYear $t.MaxYear
            if ($note) { Write-Log ('{0}_{1}.pst: {2}' -f $FilePrefix, $t.Label, $note.Text) $note.Level }
        }
    }
    $needed = [long](($summary | Measure-Object Bytes -Sum).Sum)
    try {
        $free = (New-Object System.IO.DriveInfo([System.IO.Path]::GetPathRoot($OutDir))).AvailableFreeSpace
        if ($free -lt 1.3 * $needed) { Write-Log ('Free space {0} may not be enough for {1} of data.' -f (Format-Size $free), (Format-Size $needed)) 'WARN' }
    } catch { }
    foreach ($s in $summary) { if ($s.Bytes -gt 40GB) { Write-Log ('{0}: {1} is close to the 50 GB PST limit; split the years.' -f $s.File, $s.Size) 'WARN' } }
    if ($PlanOnly) {
        $allYears = @{}; foreach ($y in $years) { $allYears[$y] = $true }
        foreach ($f in $plan.Folders) {
            $n = (Select-TargetItems -Items $f.Items -Set $allYears).Count
            if ($n -gt 0) { Write-Log ('Included: {0} ({1} item(s), {2})' -f $f.Path, $n, $(if ($script:ItemTypeNames.ContainsKey($f.Type)) { $script:ItemTypeNames[$f.Type] } else { $f.Type })) 'INFO' }
        }
        if ($Contacts -and $plan.Scanned -gt 0) { Write-Log ('The contacts would also be written to {0}_Contacts.csv.' -f $FilePrefix) 'INFO' }
        Write-Log 'Plan only: nothing was copied.' 'OK'
        return
    }

    # ---- Copy, target by target ----
    # The PST files are created and opened in Outlook before the separate MAPI session is opened,
    # so the Outlook profile is not changed while that session uses it.
    Test-PstPolicy
    $pstByLabel = @{}
    foreach ($s in $summary) {
        if ($s.Items -eq 0) { continue }
        Write-Log ('Opening {0} in Outlook ...' -f $s.File) 'INFO'
        $p = Open-TargetPst -Ns $ns -Target $s.Target
        $pstList += $p
        $pstByLabel[$s.Target.Label] = $p
    }
    Reset-Mapi
    Write-Log ('MAPI session opened on profile "{0}".' -f $script:ProfileName) 'OK'
    $counter = @{ Done = 0; Copied = 0; Bytes = [long]0; TotalBytes = [long](($summary | Measure-Object Bytes -Sum).Sum); Total = [int](($summary | Measure-Object Items -Sum).Sum); Watch = [System.Diagnostics.Stopwatch]::StartNew() }
    $allOk = $true
    foreach ($s in $summary) {
        $t = $s.Target
        if ($s.Items -eq 0) { Write-Log ('{0}: no items, skipped.' -f $s.File) 'INFO'; continue }
        Write-Log ('{0}: {1} item(s), {2} in {3} folder(s)' -f $s.File, $s.Items, $s.Size, $s.Folders) 'STEP'
        $pst = $pstByLabel[$t.Label]
        $journalFile = Join-Path $OutDir ('{0}_{1}.nokey.txt' -f $FilePrefix, $t.Label)
        $journal = @{}
        if (Test-Path -LiteralPath $journalFile) { foreach ($l in [System.IO.File]::ReadAllLines($journalFile)) { if ($l.Trim()) { $journal[$l.Trim()] = $true } } }
        $checks = @()
        $targetWatch = [System.Diagnostics.Stopwatch]::StartNew()
        foreach ($f in $plan.Folders) {
            $mine = Select-TargetItems -Items $f.Items -Set $t.Years
            if ($mine.Count -eq 0) { continue }
            $left = Copy-FolderYear -Ns $ns -Folder $f -Items $mine -Pst $pst -TypeByPath $typeByPath -Journal $journal -JournalFile $journalFile -Counter $counter
            $inPst = -1
            try { $inPst = [int]$script:Mapi.CountItems((Get-MapiFolder -StoreId $pst.StoreId -FolderId $pst.Folders[$f.Path] -Write $true)) } catch { }
            $status = if ($left -eq 0 -and $inPst -ge $mine.Count) { 'OK' } else { 'INCOMPLETE' }
            if ($status -ne 'OK') { $allOk = $false }
            $checks += [pscustomobject]@{ Folder = $f.Path; Expected = $mine.Count; InPst = $inPst; Missing = $left; Status = $status }
            Write-Log ('{0} {1}: {2} item(s) expected, {3} in the PST.' -f $t.Label, $f.Path, $mine.Count, $inPst) $(if ($status -eq 'OK') { 'OK' } else { 'WARN' })
        }
        $enc = if ($PSVersionTable.PSVersion.Major -ge 6) { 'utf8BOM' } else { 'UTF8' }
        $checks | Export-Csv -LiteralPath (Join-Path $OutDir ('{0}_{1}.check.csv' -f $FilePrefix, $t.Label)) -Encoding $enc -UseCulture @script:CsvArgs
        $bad = @($checks | Where-Object { $_.Status -ne 'OK' }).Count
        Write-Log ('{0}: done in {1:hh\:mm\:ss}; {2} folder(s) complete, {3} incomplete. File size {4}.' -f $s.File, $targetWatch.Elapsed, ($checks.Count - $bad), $bad, (Format-Size (Get-Item -LiteralPath $pst.Path).Length)) $(if ($bad) { 'WARN' } else { 'OK' })
    }
    Write-Progress -Activity 'Copying' -Completed
    if ($Contacts -and $counter.Total -gt 0) {
        $csvPath = Join-Path $OutDir ('{0}_Contacts.csv' -f $FilePrefix)
        try { $csvOk = Export-ContactTable -Ns $ns -Folders $plan.Folders -Path $csvPath }
        catch {
            $csvOk = $false
            Write-Log ('{0}: not written: {1}' -f (Split-Path $csvPath -Leaf), (Get-InnerException $_).Message) 'WARN'
            Write-Log ($_ | Out-String) 'WARN' -FileOnly
        }
        if (-not $csvOk) { $exitCode = 2 }
    }
    if (-not $allOk) {
        Write-Log 'Some folders are incomplete. Run the same command again: only missing items are copied.' 'WARN'
        $exitCode = 2
    } else {
        Write-Log ('{0} complete ({1} item(s) copied in this run).' -f $(if ($Contacts) { 'The contacts PST is' } else { 'All requested years are' }), $counter.Copied) 'OK'
    }
} catch {
    $ex = Get-InnerException $_
    $hint = Get-MapiHint $ex.HResult
    Write-Log ('{0}{1}' -f $ex.Message, $(if ($hint) { "  $hint" } else { '' })) 'FAIL'
    Write-Log ($_ | Out-String) 'FAIL' -FileOnly
    Write-Log 'Run the same command again to continue: items already in the PST files are not copied again.' 'INFO'
    $exitCode = 1
} finally {
    Set-KeepAwake $false
    Write-Progress -Activity 'Copying' -Completed
    if ($null -ne $script:Mapi) { try { $script:Mapi.Dispose() } catch { } }
    foreach ($p in $pstList) {
        if (-not $KeepAttached) {
            $root = $null
            try { $root = $p.Store.GetRootFolder(); $ol.Ns.RemoveStore($root) } catch { Write-Log ('{0}_{1}.pst could not be closed in Outlook: {2}' -f $FilePrefix, $p.Label, $_.Exception.Message) 'WARN' }
            finally { Clear-ComObject $root }
        }
        Clear-ComObject $p.Store
    }
    Disconnect-Outlook $ol
    [System.GC]::Collect(); [System.GC]::WaitForPendingFinalizers()
    if ($script:LogFile) { Write-Host ('Log: {0}' -f $script:LogFile) -ForegroundColor DarkGray }
}
exit $exitCode
