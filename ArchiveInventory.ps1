#Requires -Version 5.1
<#
.SYNOPSIS
    Read-only inventory of the Exchange Online archive (Online Archive) through classic Outlook,
    and a check of what an export by year would need.

.DESCRIPTION
    ArchiveInventory uses the running classic Outlook session (no extra sign-in, no admin rights).
    It walks the folder tree of the Online Archive and counts items per folder and per year. Items
    are not opened: only message class, size and dates are read through Folder.GetTable. Nothing in
    the mailbox or the archive is changed.

    Checks: Outlook COM access, stores of the profile, PST group policies, free disk space, saving
    one item as .msg (the file is deleted at once) and, with -TestPst, creating a PST file.

    Output folder (default: ArchiveInventory_<date-time> next to the script):
      folders.csv  one row per folder: path, item type, items, size, first and last date
      years.csv    one row per folder, date rule and year: items and size
                   Rule    = received (or sent) date for mail, start for calendar items,
                             creation date otherwise
                   Created = creation date; in an archive this is often the archiving date
      checks.txt   the environment checks, also shown in the console
    Only folder names, counts and sizes are written; no subjects, senders or bodies.

.PARAMETER StoreName
    Display name (wildcards allowed) of the archive store, for example 'Online Archive*'.
    Default: the Exchange store whose name contains 'Archiv'; you are asked if there are several.

.PARAMETER OutDir
    Output folder. Windows environment variables are allowed.

.PARAMETER TestPst
    Also test creating a PST file: an empty PST is added to the Outlook profile, removed again at
    once and deleted. Without this switch the Outlook profile is not touched.

.EXAMPLE
    .\ArchiveInventory.ps1
.EXAMPLE
    .\ArchiveInventory.ps1 -TestPst

.NOTES
    Version 0.1.3. Run in a normal PowerShell window (not as Administrator) while classic Outlook
    is open.

    Requirements:
      - Windows with classic Outlook (Microsoft 365 Apps / Outlook 2016 or later) and a configured
        mail profile; New Outlook does not support automation.
      - Windows PowerShell 5.1 (built into Windows 10/11) or PowerShell 7. No modules are needed.
      - No admin rights; the script works with the permissions of the signed-in Outlook user.
      - If scripts are blocked: Set-ExecutionPolicy -Scope CurrentUser RemoteSigned, and for a
        downloaded file: Unblock-File .\ArchiveInventory.ps1
#>
[CmdletBinding()]
param(
    [string]$StoreName,
    [string]$OutDir,
    [switch]$TestPst
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$script:Version = '0.1.3'
# -NoTypeInformation is needed in Windows PowerShell 5.1 and obsolete in PowerShell 7
$script:CsvArgs = @{}
if ($PSVersionTable.PSVersion.Major -lt 6) { $script:CsvArgs['NoTypeInformation'] = $true }
$script:ScriptDir = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
$script:Inv = [System.Globalization.CultureInfo]::InvariantCulture
$script:IsPS7 = $PSVersionTable.PSVersion.Major -ge 6
$script:CheckLines = New-Object System.Collections.Generic.List[string]
$script:Folders = New-Object System.Collections.Generic.List[object]
$script:Years = @{}
$script:Sample = $null          # EntryID of a mail folder with items, for the .msg test
$script:ColumnWarned = @{}

# MAPI property tags read through Folder.GetTable. Date values come back in UTC.
$script:Tag = [ordered]@{
    Class    = 'http://schemas.microsoft.com/mapi/proptag/0x001A001F'   # PR_MESSAGE_CLASS
    Size     = 'http://schemas.microsoft.com/mapi/proptag/0x0E080003'   # PR_MESSAGE_SIZE
    Received = 'http://schemas.microsoft.com/mapi/proptag/0x0E060040'   # PR_MESSAGE_DELIVERY_TIME
    Sent     = 'http://schemas.microsoft.com/mapi/proptag/0x00390040'   # PR_CLIENT_SUBMIT_TIME
    Created  = 'http://schemas.microsoft.com/mapi/proptag/0x30070040'   # PR_CREATION_TIME
    Start    = 'http://schemas.microsoft.com/mapi/proptag/0x00600040'   # PR_START_DATE (calendar)
}
$script:ItemTypes = @{ 0 = 'Mail'; 1 = 'Calendar'; 2 = 'Contacts'; 3 = 'Tasks'; 4 = 'Journal'; 5 = 'Notes' }
$script:StoreTypes = @{ 0 = 'PrimaryExchangeMailbox'; 1 = 'ExchangeMailbox'; 2 = 'ExchangePublicFolder'; 3 = 'NotExchange'; 4 = 'AdditionalExchangeMailbox' }

# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------
function Write-Check {
    param([string]$Message, [ValidateSet('INFO', 'OK', 'WARN', 'FAIL', 'STEP')][string]$Level = 'INFO')
    $color = switch ($Level) { 'OK' { 'Green' } 'WARN' { 'Yellow' } 'FAIL' { 'Red' } 'STEP' { 'Cyan' } default { 'Gray' } }
    $line = '[{0,-4}] {1}' -f $Level, $Message
    Write-Host $line -ForegroundColor $color
    $script:CheckLines.Add($line)
}

function Clear-ComObject {
    param($Object)
    if ($null -ne $Object -and [System.Runtime.InteropServices.Marshal]::IsComObject($Object)) {
        try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($Object) } catch { }
    }
}

function Test-IsAdmin {
    try {
        $id = [System.Security.Principal.WindowsIdentity]::GetCurrent()
        return (New-Object System.Security.Principal.WindowsPrincipal($id)).IsInRole([System.Security.Principal.WindowsBuiltInRole]::Administrator)
    } catch { return $false }
}

function Format-Size {
    param([double]$Bytes)
    if ($Bytes -ge 1GB) { return ('{0:N2} GB' -f ($Bytes / 1GB)) }
    if ($Bytes -ge 1MB) { return ('{0:N1} MB' -f ($Bytes / 1MB)) }
    return ('{0:N0} KB' -f ($Bytes / 1KB))
}

function ConvertFrom-TableDate {
    # Table values of PT_SYSTIME properties are UTC; 4501-01-01 means "no date" in Outlook.
    param($Value)
    if ($null -eq $Value -or $Value -is [System.DBNull]) { return $null }
    try { $d = [datetime]$Value } catch { return $null }
    if ($d.Year -lt 1980 -or $d.Year -ge 4500) { return $null }
    return [datetime]::SpecifyKind($d, [System.DateTimeKind]::Utc).ToLocalTime()
}

function Get-HResults {
    param($ErrorRecord)
    $list = @(); $ex = $ErrorRecord.Exception
    while ($null -ne $ex) { $list += $ex.HResult; $ex = $ex.InnerException }
    return $list
}

# ---------------------------------------------------------------------------
# Outlook
# ---------------------------------------------------------------------------
function Connect-Outlook {
    Write-Check 'Connecting to Outlook ...' 'STEP'
    try {
        $app = New-Object -ComObject Outlook.Application
    } catch {
        $hr = @(Get-HResults $_)
        if ($hr -contains -2146959355 -or $_.Exception.Message -match '80080005') {
            throw "Outlook could not be reached (0x80080005): PowerShell probably runs as Administrator while Outlook runs as a normal user. Start PowerShell normally."
        }
        if ($hr -contains -2147221164 -or $_.Exception.Message -match '80040154') {
            throw "Outlook COM is not available (0x80040154): classic Outlook is needed; New Outlook does not support automation."
        }
        throw
    }
    $ns = $app.GetNamespace('MAPI')
    try { $ns.Logon([Type]::Missing, [Type]::Missing, $false, $false) } catch { }
    Write-Check ('Outlook {0}, profile "{1}", signed in as {2}.' -f $app.Version, $ns.CurrentProfileName, $ns.CurrentUser.Name) 'OK'
    try {
        $mode = (Get-ItemProperty -LiteralPath 'HKCU:\Software\Microsoft\Office\16.0\Outlook\Preferences' -ErrorAction Stop).UseNewOutlook
        if ($mode -eq 1) { Write-Check 'The "New Outlook" switch is on in the registry; classic Outlook still answered COM.' 'WARN' }
    } catch { }
    return @{ App = $app; Ns = $ns }
}

function Get-StoreList {
    param($Ns)
    $list = @()
    foreach ($s in $Ns.Stores) {
        $type = -1; $cached = $null; $file = ''
        try { $type = [int]$s.ExchangeStoreType } catch { }
        try { $cached = [bool]$s.IsCachedExchange } catch { }
        try { $file = [string]$s.FilePath } catch { }
        $list += [pscustomobject]@{
            DisplayName = [string]$s.DisplayName
            Type        = $(if ($script:StoreTypes.ContainsKey($type)) { $script:StoreTypes[$type] } else { [string]$type })
            TypeId      = $type
            Cached      = $cached
            FilePath    = $file
            StoreID     = [string]$s.StoreID
        }
        Clear-ComObject $s
    }
    return $list
}

function Select-ArchiveStore {
    param([object[]]$Stores)
    if ($StoreName) {
        $c = @($Stores | Where-Object { $_.DisplayName -like $StoreName })
    } else {
        $c = @($Stores | Where-Object { $_.DisplayName -match 'Archiv' -and $_.TypeId -ne 3 -and -not $_.FilePath })
    }
    if ($c.Count -eq 1) { return $c[0] }
    if ($c.Count -eq 0) {
        throw ('No archive store found{0}. Use -StoreName with one of the names listed above.' -f $(if ($StoreName) { " for '$StoreName'" } else { '' }))
    }
    for ($i = 0; $i -lt $c.Count; $i++) { Write-Host ('  [{0}] {1}' -f ($i + 1), $c[$i].DisplayName) }
    while ($true) {
        $t = (Read-Host 'Store to inventory (number)').Trim()
        if ($t -match '^\d+$' -and [int]$t -ge 1 -and [int]$t -le $c.Count) { return $c[[int]$t - 1] }
    }
}

# ---------------------------------------------------------------------------
# Inventory
# ---------------------------------------------------------------------------
function Add-YearCount {
    param([string]$Path, [string]$Basis, $Date, [long]$Bytes)
    $year = if ($null -eq $Date) { '(none)' } else { [string]$Date.Year }
    $key = '{0}|{1}|{2}' -f $Path, $Basis, $year
    $e = $script:Years[$key]
    if ($null -eq $e) {
        $e = [pscustomobject]@{ Folder = $Path; Basis = $Basis; Year = $year; Items = 0; Bytes = [long]0 }
        $script:Years[$key] = $e
    }
    $e.Items++
    $e.Bytes += $Bytes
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
                Write-Check ('Column {0} cannot be read through a table ({1}); it is left out.' -f $name, $_.Exception.Message) 'WARN'
            }
        }
    }
    return $map
}

function Invoke-Folder {
    param($Folder, [string]$Path, [string]$StoreId)
    $type = -1
    try { $type = [int]$Folder.DefaultItemType } catch { }
    $count = 0; $bytes = [long]0; $noDate = 0; $first = $null; $last = $null; $err = ''
    Write-Progress -Activity 'Reading the archive' -Status $Path
    $table = $null
    try {
        $table = $Folder.GetTable()
        $map = Add-TableColumns $table
        while (-not $table.EndOfTable) {
            $row = $table.GetNextRow()
            try { $v = $row.GetValues() } finally { Clear-ComObject $row }
            $count++
            $get = { param($n) if ($map.ContainsKey($n)) { $v[$map[$n]] } else { $null } }
            $cls = [string](& $get 'Class')
            $sz = [long]0
            $raw = & $get 'Size'
            if ($null -ne $raw -and $raw -isnot [System.DBNull]) { try { $sz = [long]$raw } catch { } }
            $created = ConvertFrom-TableDate (& $get 'Created')
            if ($cls -like 'IPM.Appointment*') { $d = ConvertFrom-TableDate (& $get 'Start') }
            else {
                $d = ConvertFrom-TableDate (& $get 'Received')
                if ($null -eq $d) { $d = ConvertFrom-TableDate (& $get 'Sent') }
            }
            if ($null -eq $d) { $d = $created }
            if ($null -eq $d) { $noDate++ }
            else {
                if ($null -eq $first -or $d -lt $first) { $first = $d }
                if ($null -eq $last -or $d -gt $last) { $last = $d }
            }
            $bytes += $sz
            Add-YearCount -Path $Path -Basis 'Rule' -Date $d -Bytes $sz
            Add-YearCount -Path $Path -Basis 'Created' -Date $created -Bytes $sz
            if ($count % 500 -eq 0) { Write-Progress -Activity 'Reading the archive' -Status ('{0}: {1} items' -f $Path, $count) }
        }
    } catch {
        $err = $_.Exception.Message
        Write-Check ('{0}: {1}' -f $Path, $err) 'WARN'
    } finally { Clear-ComObject $table }

    if ($null -eq $script:Sample -and $type -eq 0 -and $count -gt 0) {
        $script:Sample = @{ EntryID = [string]$Folder.EntryID; StoreID = $StoreId; Path = $Path }
    }
    $script:Folders.Add([pscustomobject]@{
            Folder   = $Path
            ItemType = $(if ($script:ItemTypes.ContainsKey($type)) { $script:ItemTypes[$type] } else { [string]$type })
            Items    = $count
            SizeMB   = [Math]::Round($bytes / 1MB, 2)
            NoDate   = $noDate
            First    = $(if ($first) { $first.ToString('yyyy-MM-dd', $script:Inv) } else { '' })
            Last     = $(if ($last) { $last.ToString('yyyy-MM-dd', $script:Inv) } else { '' })
            Error    = $err
        })

    $subs = $Folder.Folders
    try {
        foreach ($sub in $subs) {
            try {
                $child = if ($Path -eq '\') { '\' + $sub.Name } else { $Path + '\' + $sub.Name }
                Invoke-Folder -Folder $sub -Path $child -StoreId $StoreId
            } finally { Clear-ComObject $sub }
        }
    } finally { Clear-ComObject $subs }
}

# ---------------------------------------------------------------------------
# Environment checks
# ---------------------------------------------------------------------------
function Test-PstPolicies {
    $roots = @(
        'HKCU:\Software\Policies\Microsoft\Office\16.0\Outlook',
        'HKLM:\SOFTWARE\Policies\Microsoft\Office\16.0\Outlook',
        'HKCU:\Software\Microsoft\Office\16.0\Outlook\PST'
    )
    $found = 0
    foreach ($root in $roots) {
        if (-not (Test-Path -LiteralPath $root)) { continue }
        $keys = @(Get-Item -LiteralPath $root) + @(Get-ChildItem -LiteralPath $root -Recurse -ErrorAction SilentlyContinue)
        foreach ($k in $keys) {
            foreach ($n in $k.GetValueNames()) {
                if ($n -match 'PST|Export|CrossAccount|MaxLarge|WarnLarge|Archive') {
                    $found++
                    $val = $k.GetValue($n)
                    $level = if (($n -match '^(DisablePST|PSTDisableGrow|DisableCrossAccountCopy)$') -and "$val" -ne '0') { 'WARN' } else { 'INFO' }
                    Write-Check ('Policy {0}\{1} = {2}' -f ($k.Name -replace '^HKEY_CURRENT_USER', 'HKCU' -replace '^HKEY_LOCAL_MACHINE', 'HKLM'), $n, $val) $level
                }
            }
        }
    }
    if ($found -eq 0) { Write-Check 'No Outlook policies about PST, export or archive found (PST files are allowed; default PST limit 50 GB).' 'OK' }
}

function Test-FreeSpace {
    try {
        $root = [System.IO.Path]::GetPathRoot((Resolve-Path -LiteralPath $OutDir).Path)
        $drive = New-Object System.IO.DriveInfo($root)
        Write-Check ('Free space on {0}: {1}' -f $root, (Format-Size $drive.AvailableFreeSpace)) 'INFO'
        return [double]$drive.AvailableFreeSpace
    } catch {
        Write-Check ('Free disk space could not be read: {0}' -f $_.Exception.Message) 'WARN'
        return $null
    }
}

function Test-SaveAsMsg {
    param($Ns)
    if ($null -eq $script:Sample) { Write-Check 'No mail folder with items: .msg test skipped.' 'WARN'; return }
    $folder = $null; $items = $null; $item = $null
    $tmp = Join-Path $OutDir 'savetest.msg'
    try {
        $folder = $Ns.GetFolderFromID($script:Sample.EntryID, $script:Sample.StoreID)
        $items = $folder.Items
        $item = $items.GetFirst()
        $item.SaveAs($tmp, 9)   # 9 = olMSGUnicode
        $len = (Get-Item -LiteralPath $tmp).Length
        Write-Check ('Saving an item as .msg works ({0}, from {1}); the test file was deleted.' -f (Format-Size $len), $script:Sample.Path) 'OK'
    } catch {
        Write-Check ('Saving an item as .msg failed: {0}' -f $_.Exception.Message) 'FAIL'
    } finally {
        Clear-ComObject $item; Clear-ComObject $items; Clear-ComObject $folder
        if (Test-Path -LiteralPath $tmp) { Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue }
    }
}

function Test-CreatePst {
    param($Ns)
    $pst = Join-Path (Resolve-Path -LiteralPath $OutDir).Path 'pst_test.pst'
    $store = $null; $root = $null
    try {
        $Ns.AddStoreEx($pst, 2)   # 2 = olStoreUnicode (3 would be ANSI)
        foreach ($s in $Ns.Stores) {
            $fp = ''
            try { $fp = [string]$s.FilePath } catch { }
            if ($fp -and $fp -ieq $pst) { $store = $s } else { Clear-ComObject $s }
        }
        if ($null -eq $store) { throw 'the new PST did not appear in the profile' }
        $root = $store.GetRootFolder()
        $Ns.RemoveStore($root)
        Write-Check 'Creating a PST file works (test PST added to the profile and removed again).' 'OK'
    } catch {
        Write-Check ('Creating a PST file failed: {0}' -f $_.Exception.Message) 'FAIL'
    } finally {
        Clear-ComObject $root; Clear-ComObject $store
        for ($i = 0; $i -lt 10 -and (Test-Path -LiteralPath $pst); $i++) {
            try { Remove-Item -LiteralPath $pst -Force } catch { Start-Sleep -Seconds 1 }
        }
        if (Test-Path -LiteralPath $pst) { Write-Check ('The test file {0} is still locked by Outlook; delete it later.' -f $pst) 'WARN' }
    }
}

# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
$ol = $null
try {
    $stamp = (Get-Date).ToString('yyyyMMdd-HHmmss', $script:Inv)
    if (-not $OutDir) { $OutDir = Join-Path $script:ScriptDir ('ArchiveInventory_' + $stamp) }
    $OutDir = [Environment]::ExpandEnvironmentVariables($OutDir)
    if (-not (Test-Path -LiteralPath $OutDir)) { [void](New-Item -ItemType Directory -Path $OutDir) }
    Write-Check ('ArchiveInventory {0}, PowerShell {1}, output: {2}' -f $script:Version, $PSVersionTable.PSVersion, $OutDir) 'STEP'
    if (Test-IsAdmin) { Write-Check 'PowerShell runs as Administrator; Outlook COM may fail with 0x80080005.' 'WARN' }

    $ol = Connect-Outlook
    $ns = $ol.Ns

    $stores = @(Get-StoreList -Ns $ns)
    Write-Check 'Stores in the Outlook profile:' 'STEP'
    $stores | Select-Object DisplayName, Type, Cached, FilePath | Format-Table -AutoSize | Out-Host
    foreach ($s in $stores) { $script:CheckLines.Add(('       store: {0} | {1} | cached={2} | {3}' -f $s.DisplayName, $s.Type, $s.Cached, $s.FilePath)) }

    $arch = Select-ArchiveStore -Stores $stores
    Write-Check ('Archive store: {0} ({1}, cached={2})' -f $arch.DisplayName, $arch.Type, $arch.Cached) 'OK'

    Write-Check 'Reading the folder tree (items are not opened) ...' 'STEP'
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $storeObj = $ns.GetStoreFromID($arch.StoreID)
    $rootFolder = $storeObj.GetRootFolder()
    try { Invoke-Folder -Folder $rootFolder -Path '\' -StoreId $arch.StoreID }
    finally { Clear-ComObject $rootFolder; Clear-ComObject $storeObj; Write-Progress -Activity 'Reading the archive' -Completed }
    $totalItems = ($script:Folders | Measure-Object Items -Sum).Sum
    $totalMB = ($script:Folders | Measure-Object SizeMB -Sum).Sum
    Write-Check ('{0} folders, {1} items, {2} (read in {3:N0} s).' -f $script:Folders.Count, $totalItems, (Format-Size ($totalMB * 1MB)), $sw.Elapsed.TotalSeconds) 'OK'

    Write-Check 'Export checks:' 'STEP'
    Test-PstPolicies
    $free = Test-FreeSpace
    if ($null -ne $free -and $free -lt 2.5 * $totalMB * 1MB) {
        Write-Check 'Free space is less than 2.5 x the archive size; an export (plus temporary files) may not fit.' 'WARN'
    }
    Test-SaveAsMsg -Ns $ns
    if ($TestPst) { Test-CreatePst -Ns $ns } else { Write-Check 'PST creation not tested (use -TestPst).' 'INFO' }

    # ---- Output files ----
    $enc = if ($script:IsPS7) { 'utf8BOM' } else { 'UTF8' }
    $script:Folders | Export-Csv -LiteralPath (Join-Path $OutDir 'folders.csv') -Encoding $enc -UseCulture @script:CsvArgs
    $yearRows = @($script:Years.Values | Sort-Object Folder, Basis, Year | Select-Object Folder, Basis, Year, Items, @{ n = 'SizeMB'; e = { [Math]::Round($_.Bytes / 1MB, 2) } })
    $yearRows | Export-Csv -LiteralPath (Join-Path $OutDir 'years.csv') -Encoding $enc -UseCulture @script:CsvArgs

    # ---- Console summary ----
    $byYear = foreach ($basis in @('Rule', 'Created')) {
        foreach ($g in @($script:Years.Values | Where-Object { $_.Basis -eq $basis } | Group-Object Year)) {
            [pscustomobject]@{
                Basis = $basis; Year = $g.Name
                Items = ($g.Group | Measure-Object Items -Sum).Sum
                Bytes = ($g.Group | Measure-Object Bytes -Sum).Sum
            }
        }
    }
    $years = @($byYear | Select-Object -ExpandProperty Year -Unique | Sort-Object)
    $table = foreach ($y in $years) {
        $r = @($byYear | Where-Object { $_.Basis -eq 'Rule' -and $_.Year -eq $y })
        $c = @($byYear | Where-Object { $_.Basis -eq 'Created' -and $_.Year -eq $y })
        [pscustomobject]@{
            Year           = $y
            Items          = [long]$(if ($r) { $r[0].Items } else { 0 })
            Size           = $(if ($r) { Format-Size $r[0].Bytes } else { '' })
            'ByCreatedDate' = [long]$(if ($c) { $c[0].Items } else { 0 })
        }
    }
    $script:CheckLines.Add('')
    $script:CheckLines.Add('Per year (Items/Size = received/sent date for mail, start for calendar; ByCreatedDate = creation date):')
    $text = ($table | Format-Table -AutoSize | Out-String).TrimEnd()
    $script:CheckLines.Add($text)
    Write-Host ''
    Write-Host 'Per year (Items/Size by received/sent or start date; ByCreatedDate for comparison):' -ForegroundColor Cyan
    Write-Host $text
    Write-Host ''
    Write-Host 'Largest folders:' -ForegroundColor Cyan
    $top = ($script:Folders | Sort-Object SizeMB -Descending | Select-Object -First 15 Folder, ItemType, Items, SizeMB, First, Last | Format-Table -AutoSize | Out-String).TrimEnd()
    Write-Host $top
    $script:CheckLines.Add(''); $script:CheckLines.Add('Largest folders:'); $script:CheckLines.Add($top)

    [System.IO.File]::WriteAllLines((Join-Path $OutDir 'checks.txt'), $script:CheckLines, (New-Object System.Text.UTF8Encoding($true)))
    Write-Host ''
    Write-Check ('Done. Files: folders.csv, years.csv, checks.txt in {0}' -f $OutDir) 'OK'
    exit 0
} catch {
    Write-Check $_.Exception.Message 'FAIL'
    if ($OutDir -and (Test-Path -LiteralPath $OutDir)) {
        try { [System.IO.File]::WriteAllLines((Join-Path $OutDir 'checks.txt'), $script:CheckLines, (New-Object System.Text.UTF8Encoding($true))) } catch { }
    }
    exit 1
} finally {
    if ($null -ne $ol) {
        Clear-ComObject $ol.Ns; Clear-ComObject $ol.App
        [System.GC]::Collect(); [System.GC]::WaitForPendingFinalizers()
    }
}
