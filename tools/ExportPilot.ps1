#Requires -Version 5.1
<#
.SYNOPSIS
    Pilot for the archive export: copies one archive folder and a few recurring calendar series
    into a new test PST with Extended MAPI CopyMessages, the way Outlook itself copies items.

.DESCRIPTION
    1. Classic Outlook (COM): finds the archive store and the folder, lists the item EntryIDs
       (Folder.GetTable, items are not opened), creates a new PST in the profile with a folder
       for the mail and a Calendar folder.
    2. Extended MAPI (mapi32.dll, called from PowerShell through a small C# helper): logs on to the
       same Outlook profile in a separate session, opens the archive read-only and the PST for
       writing, and copies the items with IMAPIFolder::CopyMessages. Nothing is created, changed or
       deleted in the archive.
    3. Counts the copied items in the PST. The PST stays open in Outlook so it can be checked;
       close it afterwards with right-click > Close "Export pilot ...".

    Output: ExportPilot_<date-time>.pst and pilot.txt in the output folder.

.PARAMETER StoreName
    Display name of the archive store, e.g. 'Online Archive - name@example.org' (wildcards allowed,
    but the name must match exactly one store).

.PARAMETER Folder
    Archive folder to copy, as a path from the root of the store. Default: '\Test01'.

.PARAMETER CalendarSample
    Number of recurring series to copy from '\Calendar' (0 = none). Default: 5.

.PARAMETER BatchSize
    Items per CopyMessages call. Default: 50.

.PARAMETER OutDir
    Output folder. Default: 'pilot' next to the script.

.EXAMPLE
    .\ExportPilot.ps1 -StoreName 'Online Archive - name@example.org'

.NOTES
    Version 0.1.4. Run in a normal PowerShell window (not as Administrator) with the same bitness
    as Office (normally 64-bit), while classic Outlook is open.

    Requirements:
      - Windows with classic Outlook (Microsoft 365 Apps / Outlook 2016 or later) and a configured
        mail profile; New Outlook does not support automation.
      - Windows PowerShell 5.1 (built into Windows 10/11) or PowerShell 7. No modules are needed:
        the Extended MAPI helper is compiled at run time with Add-Type.
      - PowerShell must have the same bitness as Office (normally 64-bit). Do not use
        "Windows PowerShell (x86)" with 64-bit Office.
      - No admin rights; the script works with the permissions of the signed-in Outlook user.
      - If scripts are blocked: Set-ExecutionPolicy -Scope CurrentUser RemoteSigned, and for a
        downloaded file: Unblock-File .\ExportPilot.ps1
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$StoreName,
    [string]$Folder = '\Test01',
    [ValidateRange(0, 100)][int]$CalendarSample = 5,
    [ValidateRange(1, 500)][int]$BatchSize = 50,
    [string]$OutDir
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$script:Version = '0.1.4'
$script:ScriptDir = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
$script:Inv = [System.Globalization.CultureInfo]::InvariantCulture
$script:Lines = New-Object System.Collections.Generic.List[string]

# ---------------------------------------------------------------------------
# Extended MAPI helper (C#). Methods are called through the vtables, so no MAPI headers or
# interop assemblies are needed. Slot numbers follow mapidefs.h / mapix.h.
# ---------------------------------------------------------------------------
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
function Write-Line {
    param([string]$Message, [ValidateSet('INFO', 'OK', 'WARN', 'FAIL', 'STEP')][string]$Level = 'INFO')
    $color = switch ($Level) { 'OK' { 'Green' } 'WARN' { 'Yellow' } 'FAIL' { 'Red' } 'STEP' { 'Cyan' } default { 'Gray' } }
    $line = '[{0,-4}] {1}' -f $Level, $Message
    Write-Host $line -ForegroundColor $color
    $script:Lines.Add($line)
}

function Clear-ComObject {
    param($Object)
    if ($null -ne $Object -and [System.Runtime.InteropServices.Marshal]::IsComObject($Object)) {
        try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($Object) } catch { }
    }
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
            if (-not $told) { Write-Line ('Outlook is starting or busy; trying again for up to {0} seconds. If Outlook shows a window with a question, answer it.' -f $LimitSeconds) 'INFO'; $told = $true }
            Start-Sleep -Seconds $PauseSeconds
        }
    }
}

function ConvertFrom-Hex {
    param([string]$Hex)
    $bytes = New-Object byte[] ($Hex.Length / 2)
    for ($i = 0; $i -lt $bytes.Length; $i++) { $bytes[$i] = [Convert]::ToByte($Hex.Substring(2 * $i, 2), 16) }
    return , $bytes
}

function Get-InnerMessage {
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
        -2147220987 { 'MAPI_E_NOT_INITIALIZED.' }
        -2147221219 { 'MAPI_E_FAILONEPROVIDER: one MAPI provider (Exchange or PST) failed to start.' }
        -2147221164 { 'Class not registered: Outlook is probably not the default mail program, or Office bitness differs from PowerShell.' }
        default { '' }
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
    $officeX64 = if ($null -eq $platform) { $null } else { $platform -match '64' }
    $psX64 = [Environment]::Is64BitProcess
    if ($null -eq $officeX64) {
        Write-Line ('Office bitness unknown; PowerShell is {0}-bit.' -f $(if ($psX64) { 64 } else { 32 })) 'WARN'
    } elseif ($officeX64 -ne $psX64) {
        throw ('Office is {0}-bit but this PowerShell is {1}-bit. Extended MAPI needs the same bitness: use {2}.' -f $(if ($officeX64) { 64 } else { 32 }), $(if ($psX64) { 64 } else { 32 }), $(if ($officeX64) { '64-bit PowerShell' } else { 'Windows PowerShell (x86)' }))
    } else {
        Write-Line ('Office and PowerShell are both {0}-bit.' -f $(if ($psX64) { 64 } else { 32 })) 'OK'
    }
}

function Get-FolderByPath {
    param($Root, [string]$Path)
    $current = $Root
    foreach ($part in @($Path.Trim('\').Split('\') | Where-Object { $_ })) {
        $folders = $current.Folders
        try { $next = $folders.Item($part) }
        catch { throw ("Folder '{0}' not found (part '{1}')." -f $Path, $part) }
        finally { Clear-ComObject $folders }
        $current = $next
    }
    return $current
}

function ConvertTo-HexString {
    param($Value)
    if ($null -eq $Value -or $Value -is [System.DBNull]) { return '' }
    if ($Value -is [byte[]]) { return (($Value | ForEach-Object { $_.ToString('X2') }) -join '') }
    return ([string]$Value)
}

function Get-EntryIds {
    # Long-term EntryIDs of the items of a folder (Folder.GetTable; items are not opened).
    # For Exchange stores the EntryID column of a table holds short-term IDs, which are valid only
    # in Outlook's own MAPI session; PR_LONGTERM_ENTRYID_FROM_TABLE is valid in any session.
    param($Folder, [string]$Filter, [int]$Max = 0)
    $table = if ($Filter) { $Folder.GetTable($Filter) } else { $Folder.GetTable() }
    try {
        $table.Columns.RemoveAll()
        [void]$table.Columns.Add('EntryID')
        [void]$table.Columns.Add('http://schemas.microsoft.com/mapi/proptag/0x66700102')
        $ids = New-Object System.Collections.Generic.List[string]
        $shortOnly = 0
        while (-not $table.EndOfTable) {
            $row = $table.GetNextRow()
            try {
                $v = $row.GetValues()
                $long = ConvertTo-HexString $v[1]
                if ($long) { $ids.Add($long) } else { $ids.Add((ConvertTo-HexString $v[0])); $shortOnly++ }
                if ($ids.Count -eq 1) {
                    # Diagnostics without content: length and the 4 flag bytes (00000000 = long-term).
                    Write-Line ('First item: short ID {0} bytes (flags {1}), long-term ID {2} bytes (flags {3}).' -f
                        ((ConvertTo-HexString $v[0]).Length / 2), (ConvertTo-HexString $v[0]).PadRight(8, '-').Substring(0, 8),
                        ($long.Length / 2), $(if ($long) { $long.Substring(0, 8) } else { 'none' })) 'INFO'
                }
            } finally { Clear-ComObject $row }
            if ($Max -gt 0 -and $ids.Count -ge $Max) { break }
        }
        if ($shortOnly -gt 0) { Write-Line ('{0} item(s) had no long-term ID; their short-term ID is used.' -f $shortOnly) 'WARN' }
        return , $ids.ToArray()
    } finally { Clear-ComObject $table }
}

function Copy-Items {
    param($Mapi, [IntPtr]$Source, [IntPtr]$Destination, [string[]]$EntryIds, [string]$What)
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $before = $Mapi.CountItems($Destination)
    $partial = 0
    for ($i = 0; $i -lt $EntryIds.Count; $i += $BatchSize) {
        $chunk = @($EntryIds[$i..([Math]::Min($i + $BatchSize, $EntryIds.Count) - 1)])
        $bin = New-Object 'byte[][]' $chunk.Count
        for ($j = 0; $j -lt $chunk.Count; $j++) { $bin[$j] = ConvertFrom-Hex $chunk[$j] }
        $hr = $Mapi.CopyMessages($Source, $Destination, $bin)
        if ($hr -eq [ArchiveExport.MapiSession]::MAPI_W_PARTIAL_COMPLETION) { $partial++ }
        Write-Line ('{0}: batch {1}-{2} copied{3}.' -f $What, ($i + 1), ($i + $chunk.Count), $(if ($hr -ne 0) { (' (0x{0:X8})' -f $hr) } else { '' })) 'INFO'
    }
    $copied = [int]$Mapi.CountItems($Destination) - [int]$before
    $level = if ($copied -eq $EntryIds.Count) { 'OK' } elseif ($copied -gt 0) { 'WARN' } else { 'FAIL' }
    Write-Line ('{0}: {1} of {2} item(s) copied in {3:N1} s{4}.' -f $What, $copied, $EntryIds.Count, $sw.Elapsed.TotalSeconds, $(if ($partial) { ", $partial batch(es) reported partial completion" } else { '' })) $level
}

# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
$app = $null; $ns = $null; $mapi = $null
$exitCode = 0
try {
    $stamp = (Get-Date).ToString('yyyyMMdd-HHmmss', $script:Inv)
    if (-not $OutDir) { $OutDir = Join-Path $script:ScriptDir 'pilot' }
    $OutDir = [Environment]::ExpandEnvironmentVariables($OutDir)
    if (-not (Test-Path -LiteralPath $OutDir)) { [void](New-Item -ItemType Directory -Path $OutDir) }
    $OutDir = (Resolve-Path -LiteralPath $OutDir).Path
    Write-Line ('ExportPilot {0}, PowerShell {1}, output: {2}' -f $script:Version, $PSVersionTable.PSVersion, $OutDir) 'STEP'
    Test-Bitness
    if (-not ('ArchiveExport.MapiSession' -as [type])) { Add-Type -TypeDefinition $mapiSource -Language CSharp }

    # ---- Outlook: source store, folders and EntryIDs ----
    Write-Line 'Connecting to Outlook ...' 'STEP'
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    $app = Invoke-OutlookCall -Watch $watch -Call { New-Object -ComObject Outlook.Application }
    $ns = Invoke-OutlookCall -Watch $watch -Call { $app.GetNamespace('MAPI') }
    Invoke-OutlookCall -Watch $watch -Call {
        try { $ns.Logon([Type]::Missing, [Type]::Missing, $false, $false) } catch { if (Test-OutlookBusy $_) { throw } }
    }
    $profileName = [string](Invoke-OutlookCall -Watch $watch -Call { Get-OutlookProperty $ns 'CurrentProfileName' })
    Invoke-OutlookCall -Watch $watch -Call { Clear-ComObject (Get-OutlookProperty $ns 'Stores') }   # the mailbox list is ready, too
    Write-Line ('Outlook {0}, profile "{1}".' -f $app.Version, $profileName) 'OK'

    $src = $null
    $found = @()
    foreach ($s in $ns.Stores) { if ([string]$s.DisplayName -like $StoreName) { $found += $s } else { Clear-ComObject $s } }
    if ($found.Count -ne 1) { throw ("-StoreName '{0}' matches {1} stores; it must match exactly one." -f $StoreName, $found.Count) }
    $src = $found[0]
    $srcStoreId = [string]$src.StoreID
    Write-Line ('Source store: {0}' -f $src.DisplayName) 'OK'

    $srcRoot = $src.GetRootFolder()
    $mailFolder = Get-FolderByPath -Root $srcRoot -Path $Folder
    $mailFolderId = [string]$mailFolder.EntryID
    $mailFolderName = [string]$mailFolder.Name
    $mailIds = Get-EntryIds -Folder $mailFolder
    Write-Line ('{0}: {1} item(s).' -f $Folder, $mailIds.Count) 'INFO'

    $calIds = @(); $calFolderId = $null
    if ($CalendarSample -gt 0) {
        $calFolder = Get-FolderByPath -Root $srcRoot -Path '\Calendar'
        $calFolderId = [string]$calFolder.EntryID
        # PidLidRecurring = true: recurring series (masters)
        $recurring = '@SQL="http://schemas.microsoft.com/mapi/id/{00062002-0000-0000-C000-000000000046}/0x8223000B" = 1'
        $calIds = Get-EntryIds -Folder $calFolder -Filter $recurring -Max $CalendarSample
        Write-Line ('\Calendar: {0} recurring series selected for the test.' -f $calIds.Count) 'INFO'
        Clear-ComObject $calFolder
    }
    Clear-ComObject $mailFolder; Clear-ComObject $srcRoot; Clear-ComObject $src

    # ---- Outlook: new PST with target folders ----
    $pstPath = Join-Path $OutDir ('ExportPilot_{0}.pst' -f $stamp)
    Write-Line ('Creating {0} ...' -f (Split-Path $pstPath -Leaf)) 'STEP'
    $ns.AddStoreEx($pstPath, 2)   # 2 = olStoreUnicode (3 would be ANSI)
    $dst = $null
    foreach ($s in $ns.Stores) {
        $fp = ''; try { $fp = [string]$s.FilePath } catch { }
        if ($fp -and $fp -ieq $pstPath) { $dst = $s } else { Clear-ComObject $s }
    }
    if ($null -eq $dst) { throw 'The new PST did not appear in the Outlook profile.' }
    $dstRoot = $dst.GetRootFolder()
    $dstRoot.Name = ('Export pilot {0}' -f $stamp)
    $dstFolders = $dstRoot.Folders
    $dstMail = $dstFolders.Add($mailFolderName)
    $dstMailId = [string]$dstMail.EntryID
    $dstCalId = $null
    if ($calIds.Count -gt 0) {
        $dstCal = $dstFolders.Add('Calendar', 9)   # 9 = olFolderCalendar
        $dstCalId = [string]$dstCal.EntryID
        Clear-ComObject $dstCal
    }
    $dstStoreId = [string]$dst.StoreID
    Clear-ComObject $dstMail; Clear-ComObject $dstFolders; Clear-ComObject $dstRoot; Clear-ComObject $dst
    Write-Line ('PST created and opened in Outlook as "Export pilot {0}".' -f $stamp) 'OK'

    # ---- Extended MAPI: copy ----
    Write-Line ('Opening a MAPI session on profile "{0}" ...' -f $profileName) 'STEP'
    $mapi = [ArchiveExport.MapiSession]::Logon($profileName)
    Write-Line 'MAPI session opened.' 'OK'
    $srcStore = $mapi.OpenStore((ConvertFrom-Hex $srcStoreId), $false)
    $dstStore = $mapi.OpenStore((ConvertFrom-Hex $dstStoreId), $true)
    Write-Line 'Archive opened read-only, PST opened for writing.' 'OK'

    $srcMailF = $mapi.OpenFolder($srcStore, (ConvertFrom-Hex $mailFolderId), $false)
    $dstMailF = $mapi.OpenFolder($dstStore, (ConvertFrom-Hex $dstMailId), $true)
    Copy-Items -Mapi $mapi -Source $srcMailF -Destination $dstMailF -EntryIds $mailIds -What $Folder
    $n = $mapi.CountItems($dstMailF)
    Write-Line ('PST folder {0}: {1} item(s) (expected {2}).' -f $mailFolderName, $n, $mailIds.Count) $(if ($n -eq $mailIds.Count) { 'OK' } else { 'WARN' })

    if ($calIds.Count -gt 0) {
        $srcCalF = $mapi.OpenFolder($srcStore, (ConvertFrom-Hex $calFolderId), $false)
        $dstCalF = $mapi.OpenFolder($dstStore, (ConvertFrom-Hex $dstCalId), $true)
        Copy-Items -Mapi $mapi -Source $srcCalF -Destination $dstCalF -EntryIds $calIds -What '\Calendar (recurring)'
        $n = $mapi.CountItems($dstCalF)
        Write-Line ('PST folder Calendar: {0} item(s) (expected {1}).' -f $n, $calIds.Count) $(if ($n -eq $calIds.Count) { 'OK' } else { 'WARN' })
    }

    Write-Host ''
    Write-Line ('Done. Check the folders of "Export pilot {0}" in Outlook, then close it there (right-click > Close).' -f $stamp) 'OK'
} catch {
    $inner = Get-InnerMessage $_
    $hint = Get-MapiHint $inner.HResult
    Write-Line ('{0}{1}' -f $inner.Message, $(if ($hint) { "  $hint" } else { '' })) 'FAIL'
    $script:Lines.Add(($_ | Out-String))
    $exitCode = 1
} finally {
    if ($null -ne $mapi) { $mapi.Dispose() }
    Clear-ComObject $ns; Clear-ComObject $app
    [System.GC]::Collect(); [System.GC]::WaitForPendingFinalizers()
    if ($OutDir -and (Test-Path -LiteralPath $OutDir)) {
        try { [System.IO.File]::WriteAllLines((Join-Path $OutDir 'pilot.txt'), $script:Lines, (New-Object System.Text.UTF8Encoding($true))) } catch { }
    }
}
exit $exitCode
