#Requires -Version 5.1
<#
.SYNOPSIS
    WSL Vault - back up, verify, rotate and restore WSL distributions (GUI + command line).

.DESCRIPTION
    Run with no arguments to open the GUI. Use the switches for unattended / scheduled use.

    A backup is a VHDX export (wsl --export --vhd). It is written to a local staging folder
    first, hashed (SHA256), then moved into the backup folder together with a small
    <name>.vhdx.json metadata file (hash, default user, timings). Only the newest -Keep
    backups per distribution are retained; older ones are deleted automatically.

    Exit codes: 0 = success or nothing to do, 1 = failure, 3 = another operation is running.

.EXAMPLE
    .\WslBackup.ps1
    Opens the GUI.
.EXAMPLE
    .\WslBackup.ps1 -Backup
    Backs up Ubuntu now and keeps the newest 5 backups.
.EXAMPLE
    .\WslBackup.ps1 -Backup -IfOlderThanDays 6 -SkipIfRunning -Notify
    What the scheduled task runs: only backs up when the last backup is 6+ days old.
.EXAMPLE
    .\WslBackup.ps1 -List
.EXAMPLE
    .\WslBackup.ps1 -Verify -All
.EXAMPLE
    .\WslBackup.ps1 -Restore
    Replaces Ubuntu with its newest backup (asks you to type the name to confirm).
.EXAMPLE
    .\WslBackup.ps1 -Restore -File "$env:OneDrive\WSL-Backups\Ubuntu-2026-12-03.vhdx" -NewName Ubuntu-Test
    Restores side by side as a new distribution; the original is untouched.
.EXAMPLE
    .\WslBackup.ps1 -InstallSchedule -Day Sunday -At 20:00
.EXAMPLE
    .\WslBackup.ps1 -RemoveSchedule
#>
[CmdletBinding(DefaultParameterSetName = 'Gui')]
param(
    [Parameter(ParameterSetName = 'Backup', Mandatory)][switch]$Backup,
    [Parameter(ParameterSetName = 'List', Mandatory)][switch]$List,
    [Parameter(ParameterSetName = 'Verify', Mandatory)][switch]$Verify,
    [Parameter(ParameterSetName = 'Restore', Mandatory)][switch]$Restore,
    [Parameter(ParameterSetName = 'Status', Mandatory)][switch]$Status,
    [Parameter(ParameterSetName = 'Schedule', Mandatory)][switch]$InstallSchedule,
    [Parameter(ParameterSetName = 'Unschedule', Mandatory)][switch]$RemoveSchedule,
    [Parameter(ParameterSetName = 'Shortcut', Mandatory)][switch]$CreateShortcut,

    # Common options
    [string]$Distro = 'Ubuntu',
    [string]$BackupDir,
    [ValidateRange(1, 100)][int]$Keep = 5,
    [string]$LogFile,

    # Backup options
    [Parameter(ParameterSetName = 'Backup')][int]$IfOlderThanDays = 0,
    [Parameter(ParameterSetName = 'Backup')]
    [Parameter(ParameterSetName = 'Schedule')][switch]$SkipIfRunning,
    [Parameter(ParameterSetName = 'Backup')][int]$ForceAfterDays = 14,
    [Parameter(ParameterSetName = 'Backup')]
    [Parameter(ParameterSetName = 'Restore')][switch]$Notify,

    # Verify / Restore options
    [Parameter(ParameterSetName = 'Verify')]
    [Parameter(ParameterSetName = 'Restore')][string]$File,
    [Parameter(ParameterSetName = 'Verify')][switch]$All,
    [Parameter(ParameterSetName = 'Restore')][string]$NewName,
    [Parameter(ParameterSetName = 'Restore')][string]$InstallLocation,
    [Parameter(ParameterSetName = 'Restore')][switch]$SafetyBackup,
    [Parameter(ParameterSetName = 'Restore')][switch]$Force,

    # Schedule options
    [Parameter(ParameterSetName = 'Schedule')][System.DayOfWeek]$Day = 'Sunday',
    [Parameter(ParameterSetName = 'Schedule')][ValidatePattern('^\d{1,2}:\d{2}$')][string]$At = '20:00',
    [Parameter(ParameterSetName = 'Schedule')][switch]$NoWakeTrigger
)

$ErrorActionPreference = 'Stop'

# --------------------------------------------------------------------------------------------
#  Settings
# --------------------------------------------------------------------------------------------
$script:ToolVersion = '1.0.0'
$script:ScriptPath  = $PSCommandPath
$script:AppData     = Join-Path $env:LOCALAPPDATA 'WslBackup'
$script:LogDir      = Join-Path $script:AppData 'logs'
$script:StagingDir  = Join-Path $script:AppData 'staging'
$script:TaskName    = 'WSL Vault Backup'
$script:TaskPath    = '\WslBackup\'
$script:WinPS       = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
$script:LxssKey     = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Lxss'
$script:LogSink     = $null

if (-not $BackupDir) {
    if ($env:OneDrive) { $BackupDir = Join-Path $env:OneDrive 'WSL-Backups' }
    else { $BackupDir = Join-Path $HOME 'WSL-Backups' }
}
$BackupDir = $BackupDir.TrimEnd('\')

# --------------------------------------------------------------------------------------------
#  Logging and formatting helpers
# --------------------------------------------------------------------------------------------
$script:MainLog = Join-Path $script:LogDir ('WslBackup-{0}.log' -f (Get-Date -Format 'yyyy-MM'))
$script:Utf8NoBom = New-Object System.Text.UTF8Encoding($false)

function Format-LogLine([string]$Message, [string]$Level = 'INFO') {
    '{0} [{1,-5}] {2}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Level, $Message
}

function Write-Log {
    param([string]$Message, [ValidateSet('INFO', 'OK', 'WARN', 'ERROR', 'STEP', 'DEBUG')][string]$Level = 'INFO')
    $line = Format-LogLine $Message $Level
    foreach ($path in @($script:MainLog, $LogFile)) {
        if (-not $path) { continue }
        for ($i = 0; $i -lt 5; $i++) {
            try { [IO.File]::AppendAllText($path, $line + "`r`n", $script:Utf8NoBom); break }
            catch { Start-Sleep -Milliseconds 50 }
        }
    }
    if ($script:LogSink) { & $script:LogSink $line $Level; return }
    $color = switch ($Level) { 'OK' { 'Green' } 'WARN' { 'Yellow' } 'ERROR' { 'Red' } 'STEP' { 'Magenta' } 'DEBUG' { 'DarkGray' } default { 'Gray' } }
    Write-Host $line -ForegroundColor $color
}

function Format-Size([double]$Bytes) {
    if ($Bytes -ge 1TB) { return '{0:N2} TB' -f ($Bytes / 1TB) }
    if ($Bytes -ge 1GB) { return '{0:N2} GB' -f ($Bytes / 1GB) }
    if ($Bytes -ge 1MB) { return '{0:N1} MB' -f ($Bytes / 1MB) }
    return '{0:N0} KB' -f ($Bytes / 1KB)
}

function Format-Age([datetime]$When) {
    $span = (Get-Date) - $When
    if ($span.TotalMinutes -lt 1) { return 'just now' }
    if ($span.TotalHours -lt 1) { return '{0} min ago' -f [int]$span.TotalMinutes }
    if ($span.TotalDays -lt 1) { return '{0} h ago' -f [int][math]::Floor($span.TotalHours) }
    $d = [int][math]::Floor($span.TotalDays)
    if ($d -eq 1) { return '1 day ago' }
    return '{0} days ago' -f $d
}

function Get-FreeBytes([string]$Path) {
    try {
        $root = [IO.Path]::GetPathRoot([IO.Path]::GetFullPath($Path))
        return (New-Object IO.DriveInfo($root)).AvailableFreeSpace
    } catch { return -1 }
}

function Clear-OldLogs {
    try {
        Get-ChildItem -LiteralPath (Join-Path $script:LogDir 'ui') -Filter '*.log' -File -ErrorAction SilentlyContinue |
            Where-Object { $_.LastWriteTime -lt (Get-Date).AddDays(-30) } | Remove-Item -Force -ErrorAction SilentlyContinue
        Get-ChildItem -LiteralPath $script:LogDir -Filter 'WslBackup-*.log' -File -ErrorAction SilentlyContinue |
            Where-Object { $_.LastWriteTime -lt (Get-Date).AddMonths(-12) } | Remove-Item -Force -ErrorAction SilentlyContinue
    } catch { }
}

function Send-Notification {
    param([string]$Title, [string]$Text, [ValidateSet('Info', 'Warning', 'Error')][string]$Icon = 'Info')
    try {
        Add-Type -AssemblyName System.Windows.Forms, System.Drawing
        $n = New-Object System.Windows.Forms.NotifyIcon
        try { $n.Icon = [System.Drawing.Icon]::ExtractAssociatedIcon((Join-Path $env:SystemRoot 'System32\wsl.exe')) }
        catch { $n.Icon = [System.Drawing.SystemIcons]::Information }
        $n.BalloonTipTitle = $Title
        $n.BalloonTipText = $Text
        $n.BalloonTipIcon = $Icon
        $n.Text = 'WSL Vault'
        $n.Visible = $true
        $n.ShowBalloonTip(15000)
        Start-Sleep -Seconds 6
        $n.Dispose()
    } catch { Write-Log "Notification failed: $_" 'DEBUG' }
}

# --------------------------------------------------------------------------------------------
#  WSL helpers
# --------------------------------------------------------------------------------------------
function Invoke-Wsl {
    param([Parameter(Mandatory)][string[]]$Arguments, [switch]$Quiet)
    $env:WSL_UTF8 = '1'
    $prev = $ErrorActionPreference
    $ErrorActionPreference = 'Continue'   # native stderr must not throw in Windows PowerShell 5.1
    try { $raw = & wsl.exe @Arguments 2>&1 } finally { $ErrorActionPreference = $prev }
    $code = $LASTEXITCODE
    $lines = @($raw | ForEach-Object { ("$_" -replace "`0", '').Trim() } | Where-Object { $_ })
    if (-not $Quiet) { foreach ($l in $lines) { Write-Log "  wsl> $l" 'DEBUG' } }
    [pscustomobject]@{ Code = $code; Output = $lines }
}

function Get-WslDistro {
    if (-not (Test-Path $script:LxssKey)) { return }
    $default = (Get-ItemProperty $script:LxssKey -ErrorAction SilentlyContinue).DefaultDistribution
    foreach ($k in Get-ChildItem $script:LxssKey) {
        $p = Get-ItemProperty -LiteralPath $k.PSPath
        if (-not $p.DistributionName) { continue }
        $base = ("$($p.BasePath)" -replace '^\\\\\?\\', '').TrimEnd('\')
        $vhdName = if ($p.VhdFileName) { $p.VhdFileName } else { 'ext4.vhdx' }
        [pscustomobject]@{
            Name       = [string]$p.DistributionName
            Guid       = $k.PSChildName
            BasePath   = $base
            VhdPath    = Join-Path $base $vhdName
            DefaultUid = [int]$p.DefaultUid
            Version    = [int]$p.Version
            IsDefault  = ($k.PSChildName -eq $default)
            RegPath    = $k.PSPath
        }
    }
}

function Get-RunningDistro {
    $known = @(Get-WslDistro | ForEach-Object { $_.Name })
    $r = Invoke-Wsl -Arguments @('--list', '--running', '--quiet') -Quiet
    @($r.Output | Where-Object { $known -contains $_ })
}

# --------------------------------------------------------------------------------------------
#  Backup catalogue
# --------------------------------------------------------------------------------------------
function Get-MetaPath([string]$Path) { "$Path.json" }

function Read-BackupMeta([string]$Path) {
    $m = Get-MetaPath $Path
    if (Test-Path -LiteralPath $m) {
        try { return (Get-Content -LiteralPath $m -Raw | ConvertFrom-Json) } catch { return $null }
    }
    return $null
}

function Save-BackupMeta([string]$Path, $Meta) {
    $json = $Meta | ConvertTo-Json -Depth 4
    [IO.File]::WriteAllText((Get-MetaPath $Path), $json, $script:Utf8NoBom)
}

function Set-Prop($Object, [string]$Name, $Value) {
    $Object | Add-Member -NotePropertyName $Name -NotePropertyValue $Value -Force
}

function Get-BackupList {
    param([string]$Dir = $BackupDir, [string]$ForDistro)
    if (-not (Test-Path -LiteralPath $Dir)) { return }
    $items = foreach ($f in @(Get-ChildItem -LiteralPath $Dir -Filter '*.vhdx' -File -ErrorAction SilentlyContinue)) {
        $meta = Read-BackupMeta $f.FullName

        if ($meta -and $meta.Distro) { $dName = [string]$meta.Distro }
        elseif ($f.BaseName -match '^(.+?)-\d{4}-\d{2}-\d{2}(?:_\d{6})?$') { $dName = $Matches[1] }
        else { $dName = '(unknown)' }

        $created = $f.LastWriteTime
        if ($meta -and $meta.Created) { try { $created = [datetime]$meta.Created } catch { } }

        $hash = ''; $vr = ''; $lastVerified = $null
        if ($meta) {
            $hash = [string]$meta.Hash
            $vr = [string]$meta.VerifyResult
            if ($meta.LastVerified) { try { $lastVerified = [datetime]$meta.LastVerified } catch { } }
        }
        if (-not $hash)             { $status = 'No checksum yet';          $color = '#FBBF24' }
        elseif ($vr -eq 'Mismatch') { $status = 'CORRUPT - hash mismatch';  $color = '#F87171' }
        elseif ($lastVerified)      { $status = 'Verified ' + $lastVerified.ToString('dd MMM HH:mm'); $color = '#34D399' }
        else                        { $status = 'Checksum stored';          $color = '#22D3EE' }

        # OneDrive "online-only" placeholders carry the RECALL_ON_DATA_ACCESS / Offline attributes
        $attr = [int]$f.Attributes
        $where = if (($attr -band 0x00400000) -or ($attr -band 0x1000)) { 'Cloud only' } else { 'Local' }

        [pscustomobject]@{
            Name        = $f.Name
            FullName    = $f.FullName
            Distro      = $dName
            Created     = $created
            CreatedText = $created.ToString('ddd dd MMM yyyy  HH:mm')
            Age         = Format-Age $created
            SizeBytes   = $f.Length
            SizeText    = Format-Size $f.Length
            Where       = $where
            Hash        = $hash
            Status      = $status
            StatusColor = $color
        }
    }
    $items = @($items | Sort-Object Created -Descending)
    if ($ForDistro) { $items = @($items | Where-Object { $_.Distro -eq $ForDistro }) }
    $items
}

function Invoke-Rotation {
    param([string]$Dir, [string]$ForDistro, [int]$KeepCount, [string[]]$Protect = @())
    $list = @(Get-BackupList -Dir $Dir -ForDistro $ForDistro)
    if ($list.Count -le $KeepCount) {
        Write-Log "Retention: $($list.Count) of $KeepCount backups for $ForDistro - nothing to prune."
        return
    }
    foreach ($old in @($list | Select-Object -Skip $KeepCount)) {
        if ($Protect -contains $old.FullName) {
            Write-Log "Retention: keeping $($old.Name) because it is being restored." 'WARN'
            continue
        }
        Write-Log "Retention: removing old backup $($old.Name) ($($old.SizeText))"
        Remove-Item -LiteralPath $old.FullName -Force
        $m = Get-MetaPath $old.FullName
        if (Test-Path -LiteralPath $m) { Remove-Item -LiteralPath $m -Force }
    }
}

# --------------------------------------------------------------------------------------------
#  Core operations
# --------------------------------------------------------------------------------------------
function Invoke-Backup {
    param(
        [string]$Name, [string]$Dir, [int]$KeepCount,
        [int]$OlderThanDays = 0, [switch]$SkipWhenRunning, [int]$OverdueDays = 14,
        [string[]]$Protect = @()
    )
    $sw = [Diagnostics.Stopwatch]::StartNew()
    Write-Log "Backup of '$Name' to $Dir (keep $KeepCount)" 'STEP'

    $d = Get-WslDistro | Where-Object { $_.Name -eq $Name }
    if (-not $d) {
        $names = (@(Get-WslDistro | ForEach-Object { $_.Name }) -join ', ')
        throw "Distribution '$Name' is not installed. Installed: $names"
    }
    if ($d.Version -ne 2) { throw "'$Name' is a WSL1 distribution; VHD export needs WSL2 (wsl --set-version $Name 2)." }

    $latest = @(Get-BackupList -Dir $Dir -ForDistro $Name) | Select-Object -First 1
    $ageDays = if ($latest) { ((Get-Date) - $latest.Created).TotalDays } else { [double]::MaxValue }

    if ($OlderThanDays -gt 0 -and $ageDays -lt $OlderThanDays) {
        Write-Log ("Latest backup ({0}) is {1:N1} days old, newer than {2} days - nothing to do." -f $latest.Name, $ageDays, $OlderThanDays) 'OK'
        return [pscustomobject]@{ Result = 'Skipped'; Reason = 'Recent backup exists' }
    }

    if ($SkipWhenRunning) {
        $running = @(Get-RunningDistro)
        if ($running.Count) {
            if ($ageDays -lt $OverdueDays) {
                Write-Log "WSL is in use ($($running -join ', ')); deferring so open sessions are not closed." 'WARN'
                return [pscustomobject]@{ Result = 'Skipped'; Reason = 'WSL in use' }
            }
            Write-Log "WSL is in use but the last backup is more than $OverdueDays days old - backing up anyway." 'WARN'
        }
    }

    New-Item -ItemType Directory -Force -Path $Dir, $script:StagingDir | Out-Null
    Get-ChildItem -LiteralPath $script:StagingDir -File -ErrorAction SilentlyContinue | Remove-Item -Force -ErrorAction SilentlyContinue

    # Free-space check: the export is roughly the size of the distro's current ext4.vhdx
    if (Test-Path -LiteralPath $d.VhdPath) {
        $need = [int64]((Get-Item -LiteralPath $d.VhdPath).Length * 1.05) + 1GB
        $freeStage = Get-FreeBytes $script:StagingDir
        Write-Log ("Source disk {0} is {1}; {2} free for staging." -f $d.VhdPath, (Format-Size (Get-Item -LiteralPath $d.VhdPath).Length), (Format-Size $freeStage))
        if ($freeStage -ge 0 -and $freeStage -lt $need) {
            throw ("Not enough free space: need about {0}, only {1} free on the staging drive." -f (Format-Size $need), (Format-Size $freeStage))
        }
        $stageRoot = [IO.Path]::GetPathRoot($script:StagingDir)
        $destRoot = [IO.Path]::GetPathRoot([IO.Path]::GetFullPath($Dir))
        if ($stageRoot -ne $destRoot) {
            $freeDest = Get-FreeBytes $Dir
            if ($freeDest -ge 0 -and $freeDest -lt $need) {
                throw ("Not enough free space in {0}: need about {1}, only {2} free." -f $Dir, (Format-Size $need), (Format-Size $freeDest))
            }
        }
    }

    $fileName = '{0}-{1}.vhdx' -f $Name, (Get-Date -Format 'yyyy-MM-dd_HHmmss')
    $staging = Join-Path $script:StagingDir $fileName
    $final = Join-Path $Dir $fileName

    try {
        Write-Log 'Shutting down WSL (wsl --shutdown)...'
        $null = Invoke-Wsl -Arguments @('--shutdown')
        Start-Sleep -Seconds 3

        Write-Log "Exporting '$Name' to staging (this can take several minutes)..."
        $r = Invoke-Wsl -Arguments @('--export', $Name, $staging, '--vhd')
        if ($r.Code -ne 0 -or -not (Test-Path -LiteralPath $staging)) {
            throw "wsl --export failed (exit code $($r.Code)). $($r.Output -join ' ')"
        }
        $size = (Get-Item -LiteralPath $staging).Length
        Write-Log ("Export finished: {0} in {1:mm\:ss}." -f (Format-Size $size), $sw.Elapsed) 'OK'

        Write-Log 'Computing SHA256...'
        $hash = (Get-FileHash -LiteralPath $staging -Algorithm SHA256).Hash
        Write-Log "SHA256 $hash"

        Write-Log "Moving backup into $Dir..."
        Move-Item -LiteralPath $staging -Destination $final -Force
    }
    finally {
        if (Test-Path -LiteralPath $staging) { Remove-Item -LiteralPath $staging -Force -ErrorAction SilentlyContinue }
    }

    $meta = [ordered]@{
        Distro       = $Name
        Created      = (Get-Date).ToString('s')
        SizeBytes    = $size
        Algorithm    = 'SHA256'
        Hash         = $hash
        DefaultUid   = $d.DefaultUid
        WslVersion   = $d.Version
        SourcePath   = $d.BasePath
        Computer     = $env:COMPUTERNAME
        DurationSec  = [int]$sw.Elapsed.TotalSeconds
        LastVerified = (Get-Date).ToString('s')
        VerifyResult = 'OK'
        Tool         = "WSL Vault $script:ToolVersion"
    }
    Save-BackupMeta $final ([pscustomobject]$meta)

    Invoke-Rotation -Dir $Dir -ForDistro $Name -KeepCount $KeepCount -Protect $Protect

    Write-Log ("Backup complete: {0} ({1}) in {2:hh\:mm\:ss}." -f $fileName, (Format-Size $size), $sw.Elapsed) 'OK'
    [pscustomobject]@{ Result = 'BackedUp'; File = $final; Size = $size; Duration = $sw.Elapsed }
}

function Invoke-Verify {
    param([string]$Path)
    $item = Get-Item -LiteralPath $Path
    $meta = Read-BackupMeta $item.FullName
    Write-Log "Verifying $($item.Name) ($(Format-Size $item.Length))..." 'STEP'
    $sw = [Diagnostics.Stopwatch]::StartNew()
    $hash = (Get-FileHash -LiteralPath $item.FullName -Algorithm SHA256).Hash

    if (-not $meta -or -not $meta.Hash) {
        $distroName = if ($item.BaseName -match '^(.+?)-\d{4}-\d{2}-\d{2}(?:_\d{6})?$') { $Matches[1] } else { '' }
        $uid = 0
        $src = Get-WslDistro | Where-Object { $_.Name -eq $distroName }
        if ($src) { $uid = $src.DefaultUid }
        $meta = [pscustomobject]([ordered]@{
            Distro = $distroName; Created = $item.LastWriteTime.ToString('s'); SizeBytes = $item.Length
            Algorithm = 'SHA256'; Hash = $hash; DefaultUid = $uid; Computer = $env:COMPUTERNAME
            LastVerified = (Get-Date).ToString('s'); VerifyResult = 'Baseline'; Tool = "WSL Vault $script:ToolVersion"
        })
        Save-BackupMeta $item.FullName $meta
        Write-Log "No checksum was stored for this file; saved SHA256 $hash as its baseline." 'WARN'
        return [pscustomobject]@{ File = $item.FullName; Result = 'Baseline'; Hash = $hash }
    }

    $ok = ($hash -eq [string]$meta.Hash)
    Set-Prop $meta 'LastVerified' (Get-Date).ToString('s')
    Set-Prop $meta 'VerifyResult' $(if ($ok) { 'OK' } else { 'Mismatch' })
    Save-BackupMeta $item.FullName $meta
    if ($ok) {
        Write-Log ("Integrity OK ({0:mm\:ss}) - SHA256 matches." -f $sw.Elapsed) 'OK'
        return [pscustomobject]@{ File = $item.FullName; Result = 'OK'; Hash = $hash }
    }
    Write-Log "INTEGRITY FAILURE: expected $($meta.Hash), got $hash" 'ERROR'
    [pscustomobject]@{ File = $item.FullName; Result = 'Mismatch'; Hash = $hash }
}

function Invoke-Restore {
    param(
        [string]$Path, [string]$Target, [string]$AsNewName, [string]$Location,
        [switch]$WithSafetyBackup, [switch]$Confirmed, [string]$Dir, [int]$KeepCount
    )
    $item = Get-Item -LiteralPath $Path
    $meta = Read-BackupMeta $item.FullName
    Write-Log "Restore from $($item.Name)" 'STEP'

    $v = Invoke-Verify -Path $item.FullName
    if ($v.Result -eq 'Mismatch') { throw 'The backup failed its integrity check; refusing to restore it.' }

    if ($AsNewName) {
        $name = $AsNewName
        if (Get-WslDistro | Where-Object { $_.Name -eq $name }) {
            throw "A distribution named '$name' already exists. Choose another name, or leave out -NewName to replace it."
        }
    }
    else { $name = $Target }
    if (-not $name) { throw 'No target distribution name given.' }

    $existing = Get-WslDistro | Where-Object { $_.Name -eq $name }
    $uid = 0
    if ($meta -and $meta.DefaultUid) { $uid = [int]$meta.DefaultUid }
    elseif ($existing) { $uid = $existing.DefaultUid }
    elseif ($meta -and $meta.Distro) {
        $src = Get-WslDistro | Where-Object { $_.Name -eq $meta.Distro }
        if ($src) { $uid = $src.DefaultUid }
    }
    $wasDefault = $false

    if ($existing) {
        if (-not $Confirmed) {
            $answer = Read-Host "This will UNREGISTER '$name' (its current disk is deleted) and replace it with $($item.Name). Type '$name' to confirm"
            if ($answer -ne $name) { throw 'Restore cancelled.' }
        }
        if ($WithSafetyBackup) {
            Write-Log "Taking a safety backup of the current '$name' first..." 'STEP'
            $null = Invoke-Backup -Name $name -Dir $Dir -KeepCount $KeepCount -Protect @($item.FullName)
        }
        if (-not $Location) { $Location = $existing.BasePath }
        $wasDefault = $existing.IsDefault
        Write-Log 'Shutting down WSL...'
        $null = Invoke-Wsl -Arguments @('--shutdown')
        Start-Sleep -Seconds 2
        Write-Log "Unregistering '$name'..." 'WARN'
        $r = Invoke-Wsl -Arguments @('--unregister', $name)
        if ($r.Code -ne 0) { throw "wsl --unregister failed (exit code $($r.Code))." }
    }
    elseif (-not $Location) {
        $Location = Join-Path $env:LOCALAPPDATA "WSL\$name"
    }

    $Location = $Location.TrimEnd('\')
    New-Item -ItemType Directory -Force -Path $Location | Out-Null
    if (Test-Path -LiteralPath (Join-Path $Location 'ext4.vhdx')) {
        throw "$Location already contains an ext4.vhdx. Choose an empty folder."
    }

    Write-Log "Importing '$name' into $Location (copying $(Format-Size $item.Length))..."
    $r = Invoke-Wsl -Arguments @('--import', $name, $Location, $item.FullName, '--vhd')
    if ($r.Code -ne 0) {
        if ($existing) { Write-Log "IMPORT FAILED after '$name' was unregistered. Your backups are untouched in $Dir - retry the restore." 'ERROR' }
        throw "wsl --import failed (exit code $($r.Code)). $($r.Output -join ' ')"
    }

    $new = Get-WslDistro | Where-Object { $_.Name -eq $name }
    if ($new -and $uid -gt 0) {
        Set-ItemProperty -LiteralPath $new.RegPath -Name DefaultUid -Value $uid -Type DWord
        Write-Log "Default user restored (uid $uid)."
    }
    if ($wasDefault) {
        $null = Invoke-Wsl -Arguments @('--set-default', $name)
        Write-Log "'$name' set as the default distribution again."
    }

    Write-Log 'Smoke test: starting the restored distribution...'
    $t = Invoke-Wsl -Arguments @('-d', $name, '--exec', '/bin/sh', '-c', 'echo restore-ok') -Quiet
    if ($t.Output -contains 'restore-ok') { Write-Log 'Restored distribution boots and runs commands.' 'OK' }
    else { Write-Log "Smoke test did not return the expected output: $($t.Output -join ' ')" 'WARN' }
    $null = Invoke-Wsl -Arguments @('--terminate', $name) -Quiet

    Write-Log "Restore complete: '$name' at $Location" 'OK'
    [pscustomobject]@{ Result = 'Restored'; Distro = $name; Location = $Location }
}

# --------------------------------------------------------------------------------------------
#  Scheduling
# --------------------------------------------------------------------------------------------
function Get-BackupSchedule {
    $t = Get-ScheduledTask -TaskName $script:TaskName -TaskPath $script:TaskPath -ErrorAction SilentlyContinue
    if (-not $t) { return $null }
    $info = $t | Get-ScheduledTaskInfo
    $day = 'Sunday'; $time = '20:00'; $wake = $false; $skip = $false
    foreach ($tr in $t.Triggers) {
        $cls = $tr.CimClass.CimClassName
        if ($cls -eq 'MSFT_TaskEventTrigger') { $wake = $true }
        elseif ($cls -eq 'MSFT_TaskWeeklyTrigger') {
            try { $time = ([datetime]$tr.StartBoundary).ToString('HH:mm') } catch { }
            try { $day = [string][System.DayOfWeek][int][math]::Log([int]$tr.DaysOfWeek, 2) } catch { }
        }
    }
    if ("$($t.Actions[0].Arguments)" -match '-SkipIfRunning') { $skip = $true }
    [pscustomobject]@{
        State      = [string]$t.State
        NextRun    = $info.NextRunTime
        LastRun    = $info.LastRunTime
        LastResult = $info.LastTaskResult
        Day        = $day
        Time       = $time
        Wake       = $wake
        SkipInUse  = $skip
    }
}

function Install-BackupSchedule {
    param(
        [string]$Name, [string]$Dir, [int]$KeepCount,
        [System.DayOfWeek]$OnDay = 'Sunday', [string]$AtTime = '20:00',
        [bool]$WakeTrigger = $true, [bool]$SkipWhenRunning = $true
    )
    $time = [datetime]::ParseExact($AtTime.PadLeft(5, '0'), 'HH:mm', [Globalization.CultureInfo]::InvariantCulture)
    $argLine = '-NoProfile -NonInteractive -ExecutionPolicy Bypass -WindowStyle Hidden -File "{0}" -Backup -Distro "{1}" -BackupDir "{2}" -Keep {3} -IfOlderThanDays 6 -Notify' -f $script:ScriptPath, $Name, $Dir, $KeepCount
    if ($SkipWhenRunning) { $argLine += ' -SkipIfRunning' }

    $action = New-ScheduledTaskAction -Execute $script:WinPS -Argument $argLine -WorkingDirectory (Split-Path $script:ScriptPath)
    $triggers = @(New-ScheduledTaskTrigger -Weekly -DaysOfWeek $OnDay -At $time)
    if ($WakeTrigger) {
        # Resume from S3 sleep/hibernate (Power-Troubleshooter 1) or from Modern Standby (Kernel-Power 507)
        $cls = Get-CimClass -Namespace 'Root/Microsoft/Windows/TaskScheduler' -ClassName 'MSFT_TaskEventTrigger'
        $wake = New-CimInstance -CimClass $cls -ClientOnly
        $wake.Enabled = $true
        $wake.Delay = 'PT5M'
        $wake.Subscription = '<QueryList><Query Id="0" Path="System"><Select Path="System">*[System[(Provider[@Name=''Microsoft-Windows-Power-Troubleshooter''] and EventID=1) or (Provider[@Name=''Microsoft-Windows-Kernel-Power''] and EventID=507)]]</Select></Query></QueryList>'
        $triggers += $wake
    }
    $settings = New-ScheduledTaskSettingsSet -StartWhenAvailable -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries `
        -ExecutionTimeLimit (New-TimeSpan -Hours 4) -MultipleInstances IgnoreNew
    $principal = New-ScheduledTaskPrincipal -UserId ([Security.Principal.WindowsIdentity]::GetCurrent().Name) -LogonType Interactive -RunLevel Limited

    Register-ScheduledTask -TaskName $script:TaskName -TaskPath $script:TaskPath -Action $action -Trigger $triggers `
        -Settings $settings -Principal $principal -Force `
        -Description "WSL Vault: weekly backup of '$Name' to $Dir, keeping $KeepCount. Catches up after sleep if a backup is overdue." | Out-Null

    $wakeText = if ($WakeTrigger) { ' + catch-up after wake' } else { '' }
    Write-Log "Scheduled: every $OnDay at $($time.ToString('HH:mm'))$wakeText." 'OK'
}

function Remove-BackupSchedule {
    if (Get-ScheduledTask -TaskName $script:TaskName -TaskPath $script:TaskPath -ErrorAction SilentlyContinue) {
        Unregister-ScheduledTask -TaskName $script:TaskName -TaskPath $script:TaskPath -Confirm:$false
        Write-Log 'Scheduled backup removed.' 'OK'
    }
    else { Write-Log 'No scheduled backup was installed.' }
}

function New-VaultShortcut {
    $shell = New-Object -ComObject WScript.Shell
    foreach ($folder in @([Environment]::GetFolderPath('Programs'), [Environment]::GetFolderPath('Desktop'))) {
        $path = Join-Path $folder 'WSL Vault.lnk'
        $lnk = $shell.CreateShortcut($path)
        $lnk.TargetPath = $script:WinPS
        $lnk.Arguments = '-NoProfile -STA -ExecutionPolicy Bypass -WindowStyle Hidden -File "{0}" -Distro "{1}" -BackupDir "{2}" -Keep {3}' -f $script:ScriptPath, $Distro, $BackupDir, $Keep
        $lnk.WorkingDirectory = Split-Path $script:ScriptPath
        $lnk.IconLocation = "$env:SystemRoot\System32\wsl.exe,0"
        $lnk.Description = 'WSL Vault - back up and restore WSL'
        $lnk.Save()
        Write-Log "Shortcut created: $path" 'OK'
    }
}

# --------------------------------------------------------------------------------------------
#  GUI (WPF)
# --------------------------------------------------------------------------------------------
$script:XamlStyles = @'
<LinearGradientBrush x:Key="AccentGradient" StartPoint="0,0" EndPoint="1,0">
  <GradientStop Color="#7C3AED" Offset="0"/>
  <GradientStop Color="#0891B2" Offset="1"/>
</LinearGradientBrush>

<Style x:Key="ChromeBtn" TargetType="Button">
  <Setter Property="Width" Value="38"/>
  <Setter Property="Height" Value="30"/>
  <Setter Property="Foreground" Value="#E0E7FF"/>
  <Setter Property="FontFamily" Value="Segoe MDL2 Assets"/>
  <Setter Property="FontSize" Value="10"/>
  <Setter Property="Cursor" Value="Hand"/>
  <Setter Property="Template">
    <Setter.Value>
      <ControlTemplate TargetType="Button">
        <Border x:Name="b" Background="Transparent" CornerRadius="6">
          <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
        </Border>
        <ControlTemplate.Triggers>
          <Trigger Property="IsMouseOver" Value="True">
            <Setter TargetName="b" Property="Background" Value="#33FFFFFF"/>
          </Trigger>
        </ControlTemplate.Triggers>
      </ControlTemplate>
    </Setter.Value>
  </Setter>
</Style>

<Style x:Key="ActionBtn" TargetType="Button">
  <Setter Property="Foreground" Value="#E6E9F2"/>
  <Setter Property="Background" Value="#1A2030"/>
  <Setter Property="BorderBrush" Value="#2E3650"/>
  <Setter Property="Padding" Value="16,9"/>
  <Setter Property="Margin" Value="0,0,10,0"/>
  <Setter Property="FontSize" Value="13"/>
  <Setter Property="FontWeight" Value="SemiBold"/>
  <Setter Property="Cursor" Value="Hand"/>
  <Setter Property="Template">
    <Setter.Value>
      <ControlTemplate TargetType="Button">
        <Border x:Name="b" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}"
                BorderThickness="1" CornerRadius="10" Padding="{TemplateBinding Padding}">
          <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
        </Border>
        <ControlTemplate.Triggers>
          <Trigger Property="IsMouseOver" Value="True">
            <Setter TargetName="b" Property="BorderBrush" Value="#22D3EE"/>
            <Setter TargetName="b" Property="Effect">
              <Setter.Value>
                <DropShadowEffect Color="#22D3EE" BlurRadius="16" ShadowDepth="0" Opacity="0.55"/>
              </Setter.Value>
            </Setter>
          </Trigger>
          <Trigger Property="IsPressed" Value="True">
            <Setter TargetName="b" Property="Opacity" Value="0.8"/>
          </Trigger>
          <Trigger Property="IsEnabled" Value="False">
            <Setter TargetName="b" Property="Opacity" Value="0.35"/>
          </Trigger>
        </ControlTemplate.Triggers>
      </ControlTemplate>
    </Setter.Value>
  </Setter>
</Style>

<Style x:Key="PrimaryBtn" TargetType="Button" BasedOn="{StaticResource ActionBtn}">
  <Setter Property="Background" Value="{StaticResource AccentGradient}"/>
  <Setter Property="BorderBrush" Value="#8B5CF6"/>
  <Setter Property="Foreground" Value="White"/>
</Style>
<Style x:Key="RestoreBtn" TargetType="Button" BasedOn="{StaticResource ActionBtn}">
  <Setter Property="Background" Value="#221B3D"/>
  <Setter Property="BorderBrush" Value="#4C3A8A"/>
  <Setter Property="Foreground" Value="#DDD6FE"/>
</Style>
<Style x:Key="DangerBtn" TargetType="Button" BasedOn="{StaticResource ActionBtn}">
  <Setter Property="Background" Value="#26141A"/>
  <Setter Property="BorderBrush" Value="#5B2130"/>
  <Setter Property="Foreground" Value="#FCA5A5"/>
</Style>

<Style x:Key="Icon" TargetType="TextBlock">
  <Setter Property="FontFamily" Value="Segoe MDL2 Assets"/>
  <Setter Property="Margin" Value="0,1,8,0"/>
  <Setter Property="VerticalAlignment" Value="Center"/>
</Style>

<Style x:Key="Card" TargetType="Border">
  <Setter Property="Background" Value="#121725"/>
  <Setter Property="BorderBrush" Value="#222A3D"/>
  <Setter Property="BorderThickness" Value="1"/>
  <Setter Property="CornerRadius" Value="12"/>
  <Setter Property="Padding" Value="18,14"/>
</Style>
<Style x:Key="CardLabel" TargetType="TextBlock">
  <Setter Property="FontSize" Value="11"/>
  <Setter Property="FontWeight" Value="SemiBold"/>
  <Setter Property="Foreground" Value="#8B93A7"/>
</Style>
<Style x:Key="CardValue" TargetType="TextBlock">
  <Setter Property="FontSize" Value="24"/>
  <Setter Property="FontWeight" Value="Bold"/>
  <Setter Property="Foreground" Value="White"/>
  <Setter Property="Margin" Value="0,6,0,2"/>
  <Setter Property="TextTrimming" Value="CharacterEllipsis"/>
</Style>
<Style x:Key="CardSub" TargetType="TextBlock">
  <Setter Property="FontSize" Value="11.5"/>
  <Setter Property="Foreground" Value="#6B7489"/>
  <Setter Property="TextTrimming" Value="CharacterEllipsis"/>
</Style>

<Style x:Key="Chip" TargetType="RadioButton">
  <Setter Property="Foreground" Value="#E0E7FF"/>
  <Setter Property="FontSize" Value="12"/>
  <Setter Property="FontWeight" Value="SemiBold"/>
  <Setter Property="Cursor" Value="Hand"/>
  <Setter Property="Margin" Value="0,0,8,6"/>
  <Setter Property="Template">
    <Setter.Value>
      <ControlTemplate TargetType="RadioButton">
        <Border x:Name="b" CornerRadius="14" Padding="13,5" Background="#22FFFFFF" BorderBrush="#40FFFFFF" BorderThickness="1">
          <ContentPresenter VerticalAlignment="Center"/>
        </Border>
        <ControlTemplate.Triggers>
          <Trigger Property="IsMouseOver" Value="True">
            <Setter TargetName="b" Property="Background" Value="#38FFFFFF"/>
          </Trigger>
          <Trigger Property="IsChecked" Value="True">
            <Setter TargetName="b" Property="Background" Value="White"/>
            <Setter Property="Foreground" Value="#312E81"/>
          </Trigger>
        </ControlTemplate.Triggers>
      </ControlTemplate>
    </Setter.Value>
  </Setter>
</Style>

<Style TargetType="TextBox">
  <Setter Property="Background" Value="#0B0E14"/>
  <Setter Property="Foreground" Value="#E6E9F2"/>
  <Setter Property="BorderBrush" Value="#2E3650"/>
  <Setter Property="CaretBrush" Value="#22D3EE"/>
  <Setter Property="Padding" Value="8,6"/>
  <Setter Property="FontSize" Value="13"/>
</Style>
<Style TargetType="CheckBox">
  <Setter Property="Foreground" Value="#E6E9F2"/>
  <Setter Property="FontSize" Value="13"/>
</Style>
<Style TargetType="RadioButton">
  <Setter Property="Foreground" Value="#E6E9F2"/>
  <Setter Property="FontSize" Value="13.5"/>
  <Setter Property="FontWeight" Value="SemiBold"/>
</Style>
'@

$script:MainXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="WSL Vault" Width="1120" Height="800" MinWidth="940" MinHeight="640"
        WindowStartupLocation="CenterScreen" WindowStyle="None" AllowsTransparency="True"
        Background="Transparent" ResizeMode="CanResizeWithGrip" FontFamily="Segoe UI">
  <Window.Resources>
%%STYLES%%
  </Window.Resources>
  <Border CornerRadius="16" Background="#0B0E14" BorderBrush="#262C3D" BorderThickness="1">
    <Grid>
      <Grid.RowDefinitions>
        <RowDefinition Height="Auto"/>
        <RowDefinition Height="Auto"/>
        <RowDefinition Height="Auto"/>
        <RowDefinition Height="*"/>
        <RowDefinition Height="Auto"/>
      </Grid.RowDefinitions>

      <!-- Header -->
      <Border x:Name="Header" Grid.Row="0" CornerRadius="16,16,0,0" Padding="26,20,16,16">
        <Border.Background>
          <LinearGradientBrush StartPoint="0,0" EndPoint="1,1">
            <GradientStop Color="#1E1B4B" Offset="0"/>
            <GradientStop Color="#3B2A8C" Offset="0.5"/>
            <GradientStop Color="#0E7490" Offset="1"/>
          </LinearGradientBrush>
        </Border.Background>
        <Grid>
          <Grid.ColumnDefinitions>
            <ColumnDefinition Width="Auto"/>
            <ColumnDefinition Width="*"/>
            <ColumnDefinition Width="Auto"/>
          </Grid.ColumnDefinitions>
          <Border Width="58" Height="58" CornerRadius="16" Background="#26FFFFFF" BorderBrush="#40FFFFFF"
                  BorderThickness="1" Margin="0,0,18,0" VerticalAlignment="Top">
            <Border.Effect><DropShadowEffect Color="#22D3EE" BlurRadius="24" ShadowDepth="0" Opacity="0.6"/></Border.Effect>
            <TextBlock Text="&#xEA18;" FontFamily="Segoe MDL2 Assets" FontSize="28" Foreground="White"
                       HorizontalAlignment="Center" VerticalAlignment="Center"/>
          </Border>
          <StackPanel Grid.Column="1">
            <StackPanel Orientation="Horizontal">
              <TextBlock Text="WSL VAULT" FontSize="26" FontWeight="Black" Foreground="White"/>
              <Border CornerRadius="8" Background="#2622D3EE" BorderBrush="#6622D3EE" BorderThickness="1"
                      Padding="8,1" Margin="12,6,0,0" VerticalAlignment="Center">
                <TextBlock x:Name="Version" Text="v1" Foreground="#A5F3FC" FontSize="11" FontWeight="SemiBold"/>
              </Border>
            </StackPanel>
            <TextBlock Text="Backup, verify and restore your WSL distributions" Foreground="#C7D2FE" FontSize="13" Margin="0,2,0,12"/>
            <WrapPanel x:Name="DistroPanel"/>
          </StackPanel>
          <StackPanel Grid.Column="2" Orientation="Horizontal" VerticalAlignment="Top">
            <Button x:Name="BtnMin" Style="{StaticResource ChromeBtn}" Content="&#xE921;"/>
            <Button x:Name="BtnClose" Style="{StaticResource ChromeBtn}" Content="&#xE8BB;"/>
          </StackPanel>
        </Grid>
      </Border>

      <!-- Stat cards -->
      <Grid Grid.Row="1" Margin="24,20,24,0">
        <Grid.ColumnDefinitions>
          <ColumnDefinition/><ColumnDefinition/><ColumnDefinition/><ColumnDefinition/>
        </Grid.ColumnDefinitions>
        <Border Grid.Column="0" Style="{StaticResource Card}" Margin="0,0,12,0">
          <StackPanel>
            <TextBlock Text="BACKUPS KEPT" Style="{StaticResource CardLabel}"/>
            <TextBlock x:Name="StatCount" Text="-" Style="{StaticResource CardValue}" Foreground="#22D3EE"/>
            <TextBlock x:Name="StatCountSub" Text="" Style="{StaticResource CardSub}"/>
          </StackPanel>
        </Border>
        <Border Grid.Column="1" Style="{StaticResource Card}" Margin="0,0,12,0">
          <StackPanel>
            <TextBlock Text="STORAGE USED" Style="{StaticResource CardLabel}"/>
            <TextBlock x:Name="StatSize" Text="-" Style="{StaticResource CardValue}" Foreground="#A78BFA"/>
            <TextBlock x:Name="StatSizeSub" Text="" Style="{StaticResource CardSub}"/>
          </StackPanel>
        </Border>
        <Border Grid.Column="2" Style="{StaticResource Card}" Margin="0,0,12,0">
          <StackPanel>
            <TextBlock Text="LAST BACKUP" Style="{StaticResource CardLabel}"/>
            <TextBlock x:Name="StatLast" Text="-" Style="{StaticResource CardValue}"/>
            <TextBlock x:Name="StatLastSub" Text="" Style="{StaticResource CardSub}"/>
          </StackPanel>
        </Border>
        <Border Grid.Column="3" Style="{StaticResource Card}">
          <StackPanel>
            <TextBlock Text="NEXT SCHEDULED" Style="{StaticResource CardLabel}"/>
            <TextBlock x:Name="StatSched" Text="-" Style="{StaticResource CardValue}" Foreground="#FBBF24"/>
            <TextBlock x:Name="StatSchedSub" Text="" Style="{StaticResource CardSub}"/>
          </StackPanel>
        </Border>
      </Grid>

      <!-- Action bar -->
      <DockPanel Grid.Row="2" Margin="24,18,24,14" LastChildFill="False">
        <Button x:Name="BtnBackup" Style="{StaticResource PrimaryBtn}" DockPanel.Dock="Left">
          <StackPanel Orientation="Horizontal"><TextBlock Style="{StaticResource Icon}" Text="&#xE896;"/><TextBlock Text="Backup now"/></StackPanel>
        </Button>
        <Button x:Name="BtnRestore" Style="{StaticResource RestoreBtn}" DockPanel.Dock="Left">
          <StackPanel Orientation="Horizontal"><TextBlock Style="{StaticResource Icon}" Text="&#xE777;"/><TextBlock Text="Restore"/></StackPanel>
        </Button>
        <Button x:Name="BtnVerify" Style="{StaticResource ActionBtn}" DockPanel.Dock="Left">
          <StackPanel Orientation="Horizontal"><TextBlock Style="{StaticResource Icon}" Text="&#xE73E;"/><TextBlock Text="Verify"/></StackPanel>
        </Button>
        <Button x:Name="BtnDelete" Style="{StaticResource DangerBtn}" DockPanel.Dock="Left">
          <StackPanel Orientation="Horizontal"><TextBlock Style="{StaticResource Icon}" Text="&#xE74D;"/><TextBlock Text="Delete"/></StackPanel>
        </Button>
        <Button x:Name="BtnRefresh" Style="{StaticResource ActionBtn}" DockPanel.Dock="Right" Margin="0" ToolTip="Refresh (F5)">
          <TextBlock Style="{StaticResource Icon}" Margin="0" Text="&#xE72C;"/>
        </Button>
        <Button x:Name="BtnLogs" Style="{StaticResource ActionBtn}" DockPanel.Dock="Right">
          <StackPanel Orientation="Horizontal"><TextBlock Style="{StaticResource Icon}" Text="&#xE8A5;"/><TextBlock Text="Logs"/></StackPanel>
        </Button>
        <Button x:Name="BtnFolder" Style="{StaticResource ActionBtn}" DockPanel.Dock="Right">
          <StackPanel Orientation="Horizontal"><TextBlock Style="{StaticResource Icon}" Text="&#xE838;"/><TextBlock Text="Open folder"/></StackPanel>
        </Button>
        <Button x:Name="BtnSchedule" Style="{StaticResource ActionBtn}" DockPanel.Dock="Right">
          <StackPanel Orientation="Horizontal"><TextBlock Style="{StaticResource Icon}" Text="&#xE823;"/><TextBlock Text="Schedule"/></StackPanel>
        </Button>
      </DockPanel>

      <!-- Backup library -->
      <Border Grid.Row="3" Style="{StaticResource Card}" Margin="24,0,24,14" Padding="0">
        <Grid>
          <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="*"/></Grid.RowDefinitions>
          <DockPanel Margin="18,14,18,10">
            <TextBlock Text="BACKUP LIBRARY" Style="{StaticResource CardLabel}" VerticalAlignment="Center"/>
            <TextBlock x:Name="LibPath" Foreground="#4B5563" FontSize="11.5" Margin="12,0,0,0" VerticalAlignment="Center"
                       TextTrimming="CharacterEllipsis"/>
          </DockPanel>
          <DataGrid x:Name="Grid" Grid.Row="1" AutoGenerateColumns="False" IsReadOnly="True" SelectionMode="Single"
                    HeadersVisibility="Column" GridLinesVisibility="None" Background="Transparent" BorderThickness="0"
                    RowBackground="#121725" AlternatingRowBackground="#0F1420" Foreground="#E6E9F2" FontSize="13"
                    RowHeight="40" CanUserResizeRows="False" CanUserAddRows="False" CanUserReorderColumns="False"
                    HorizontalScrollBarVisibility="Disabled">
            <DataGrid.ColumnHeaderStyle>
              <Style TargetType="DataGridColumnHeader">
                <Setter Property="Background" Value="#0D111B"/>
                <Setter Property="Foreground" Value="#8B93A7"/>
                <Setter Property="FontSize" Value="11"/>
                <Setter Property="FontWeight" Value="SemiBold"/>
                <Setter Property="Padding" Value="12,9"/>
                <Setter Property="BorderThickness" Value="0,1,0,1"/>
                <Setter Property="BorderBrush" Value="#222A3D"/>
              </Style>
            </DataGrid.ColumnHeaderStyle>
            <DataGrid.RowStyle>
              <Style TargetType="DataGridRow">
                <Style.Triggers>
                  <Trigger Property="IsMouseOver" Value="True">
                    <Setter Property="Background" Value="#1A2133"/>
                  </Trigger>
                  <Trigger Property="IsSelected" Value="True">
                    <Setter Property="Background" Value="#23305A"/>
                  </Trigger>
                </Style.Triggers>
              </Style>
            </DataGrid.RowStyle>
            <DataGrid.CellStyle>
              <Style TargetType="DataGridCell">
                <Setter Property="Template">
                  <Setter.Value>
                    <ControlTemplate TargetType="DataGridCell">
                      <Border Background="Transparent" Padding="12,0">
                        <ContentPresenter VerticalAlignment="Center"/>
                      </Border>
                    </ControlTemplate>
                  </Setter.Value>
                </Setter>
              </Style>
            </DataGrid.CellStyle>
            <DataGrid.Columns>
              <DataGridTemplateColumn Header="" Width="34">
                <DataGridTemplateColumn.CellTemplate>
                  <DataTemplate>
                    <Ellipse Width="10" Height="10" Fill="{Binding StatusColor}" HorizontalAlignment="Center">
                      <Ellipse.Effect><DropShadowEffect Color="White" BlurRadius="8" ShadowDepth="0" Opacity="0.3"/></Ellipse.Effect>
                    </Ellipse>
                  </DataTemplate>
                </DataGridTemplateColumn.CellTemplate>
              </DataGridTemplateColumn>
              <DataGridTextColumn Header="BACKUP" Binding="{Binding Name}" Width="2.2*">
                <DataGridTextColumn.ElementStyle>
                  <Style TargetType="TextBlock">
                    <Setter Property="FontWeight" Value="SemiBold"/>
                    <Setter Property="TextTrimming" Value="CharacterEllipsis"/>
                  </Style>
                </DataGridTextColumn.ElementStyle>
              </DataGridTextColumn>
              <DataGridTextColumn Header="DISTRO" Binding="{Binding Distro}" Width="0.9*"/>
              <DataGridTextColumn Header="CREATED" Binding="{Binding CreatedText}" Width="1.6*"/>
              <DataGridTextColumn Header="AGE" Binding="{Binding Age}" Width="0.9*"/>
              <DataGridTextColumn Header="SIZE" Binding="{Binding SizeText}" Width="0.8*"/>
              <DataGridTextColumn Header="STORED" Binding="{Binding Where}" Width="0.8*"/>
              <DataGridTemplateColumn Header="INTEGRITY" Width="1.5*">
                <DataGridTemplateColumn.CellTemplate>
                  <DataTemplate>
                    <TextBlock Text="{Binding Status}" Foreground="{Binding StatusColor}" FontWeight="SemiBold"
                               TextTrimming="CharacterEllipsis"/>
                  </DataTemplate>
                </DataGridTemplateColumn.CellTemplate>
              </DataGridTemplateColumn>
            </DataGrid.Columns>
          </DataGrid>
          <StackPanel x:Name="EmptyState" Grid.Row="1" HorizontalAlignment="Center" VerticalAlignment="Center" Visibility="Collapsed">
            <TextBlock Text="&#xE8B7;" FontFamily="Segoe MDL2 Assets" FontSize="44" Foreground="#334060" HorizontalAlignment="Center"/>
            <TextBlock Text="No backups yet" FontSize="17" FontWeight="SemiBold" Foreground="#C9D1E3" HorizontalAlignment="Center" Margin="0,12,0,4"/>
            <TextBlock Text="Click 'Backup now' to create your first one." Foreground="#6B7489" HorizontalAlignment="Center"/>
          </StackPanel>
        </Grid>
      </Border>

      <!-- Activity -->
      <Border Grid.Row="4" Style="{StaticResource Card}" Margin="24,0,24,22" Padding="0">
        <Grid>
          <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
          <DockPanel Margin="18,12,18,10">
            <TextBlock Text="ACTIVITY" Style="{StaticResource CardLabel}" VerticalAlignment="Center"/>
            <TextBlock x:Name="Elapsed" DockPanel.Dock="Right" Foreground="#8B93A7" FontFamily="Consolas" FontSize="12"
                       VerticalAlignment="Center" Margin="10,0,0,0"/>
            <Border x:Name="StatusPill" DockPanel.Dock="Right" CornerRadius="10" Padding="10,3" Background="#1A2030" HorizontalAlignment="Right">
              <TextBlock x:Name="StatusText" Text="Ready" Foreground="#9CA3AF" FontSize="11.5" FontWeight="SemiBold"/>
            </Border>
          </DockPanel>
          <ProgressBar x:Name="Progress" Grid.Row="1" Height="3" Margin="18,0,18,0" BorderThickness="0"
                       Background="#1A2030" Foreground="#22D3EE" IsIndeterminate="False" Visibility="Hidden"/>
          <RichTextBox x:Name="LogBox" Grid.Row="2" Height="170" Margin="14,6,14,12" IsReadOnly="True"
                       Background="#0A0D13" BorderThickness="0" Foreground="#C9D1E3" FontFamily="Cascadia Mono, Consolas"
                       FontSize="12" VerticalScrollBarVisibility="Auto" Padding="6">
            <FlowDocument PagePadding="0"/>
          </RichTextBox>
        </Grid>
      </Border>
    </Grid>
  </Border>
</Window>
'@

$script:RestoreXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Restore" Width="580" SizeToContent="Height" WindowStartupLocation="CenterOwner"
        WindowStyle="None" AllowsTransparency="True" Background="Transparent" ShowInTaskbar="False" FontFamily="Segoe UI">
  <Window.Resources>
%%STYLES%%
  </Window.Resources>
  <Border x:Name="Root" CornerRadius="16" Background="#11151F" BorderBrush="#4C3A8A" BorderThickness="1" Padding="28,24">
    <Border.Effect><DropShadowEffect Color="#7C3AED" BlurRadius="30" ShadowDepth="0" Opacity="0.35"/></Border.Effect>
    <StackPanel>
      <StackPanel Orientation="Horizontal">
        <TextBlock Text="&#xE777;" FontFamily="Segoe MDL2 Assets" FontSize="22" Foreground="#A78BFA" Margin="0,2,12,0"/>
        <TextBlock Text="Restore backup" FontSize="21" FontWeight="Bold" Foreground="White"/>
      </StackPanel>
      <TextBlock x:Name="RFile" Foreground="#A5B4FC" Margin="0,6,0,20" TextWrapping="Wrap" FontSize="12.5"/>

      <RadioButton x:Name="RReplace" GroupName="mode" IsChecked="True" Content="Replace"/>
      <TextBlock x:Name="RReplaceHint" Margin="22,3,0,12" Foreground="#8B93A7" FontSize="11.5" TextWrapping="Wrap"/>
      <RadioButton x:Name="RNew" GroupName="mode" Content="Restore side by side as a new distribution"/>
      <TextBlock Margin="22,3,0,6" Foreground="#8B93A7" FontSize="11.5" TextWrapping="Wrap"
                 Text="Safest option: the current distribution is not touched. Good for pulling files out of an old backup."/>
      <TextBox x:Name="RNewName" Margin="22,0,0,10" IsEnabled="False"/>

      <TextBlock Text="INSTALL LOCATION" Style="{StaticResource CardLabel}" Margin="0,10,0,6"/>
      <DockPanel>
        <Button x:Name="RBrowse" DockPanel.Dock="Right" Content="Browse..." Style="{StaticResource ActionBtn}" Padding="12,6" Margin="8,0,0,0"/>
        <TextBox x:Name="RLocation"/>
      </DockPanel>

      <CheckBox x:Name="RSafety" IsChecked="True" Margin="0,16,0,0">
        <TextBlock TextWrapping="Wrap" Text="Take a safety backup of the current distribution first (recommended)"/>
      </CheckBox>

      <Border x:Name="RWarn" Background="#2A1418" BorderBrush="#7F1D1D" BorderThickness="1" CornerRadius="10" Padding="12,10" Margin="0,16,0,0">
        <TextBlock TextWrapping="Wrap" Foreground="#FCA5A5" FontSize="12"
                   Text="Replacing shuts down WSL and permanently unregisters the current distribution (its disk is deleted) before importing the backup. Files created since the backup will be lost unless you keep the safety backup."/>
      </Border>

      <StackPanel Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,22,0,0">
        <Button x:Name="RCancel" Content="Cancel" Style="{StaticResource ActionBtn}"/>
        <Button x:Name="ROk" Content="Restore" Style="{StaticResource PrimaryBtn}" Margin="0" MinWidth="120"/>
      </StackPanel>
    </StackPanel>
  </Border>
</Window>
'@

$script:ScheduleXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Schedule" Width="560" SizeToContent="Height" WindowStartupLocation="CenterOwner"
        WindowStyle="None" AllowsTransparency="True" Background="Transparent" ShowInTaskbar="False" FontFamily="Segoe UI">
  <Window.Resources>
%%STYLES%%
  </Window.Resources>
  <Border x:Name="Root" CornerRadius="16" Background="#11151F" BorderBrush="#0E7490" BorderThickness="1" Padding="28,24">
    <Border.Effect><DropShadowEffect Color="#06B6D4" BlurRadius="30" ShadowDepth="0" Opacity="0.3"/></Border.Effect>
    <StackPanel>
      <StackPanel Orientation="Horizontal">
        <TextBlock Text="&#xE823;" FontFamily="Segoe MDL2 Assets" FontSize="22" Foreground="#22D3EE" Margin="0,2,12,0"/>
        <TextBlock Text="Automatic backups" FontSize="21" FontWeight="Bold" Foreground="White"/>
      </StackPanel>
      <TextBlock x:Name="SState" Foreground="#8B93A7" Margin="0,6,0,20" TextWrapping="Wrap" FontSize="12.5"/>

      <TextBlock Text="RUN EVERY" Style="{StaticResource CardLabel}" Margin="0,0,0,8"/>
      <Border Background="#1E1B4B" CornerRadius="12" Padding="10,8,4,4">
        <WrapPanel x:Name="SDays"/>
      </Border>

      <TextBlock Text="AT (24-HOUR, HH:MM)" Style="{StaticResource CardLabel}" Margin="0,16,0,6"/>
      <TextBox x:Name="STime" Width="110" HorizontalAlignment="Left" Text="20:00"/>

      <CheckBox x:Name="SWake" IsChecked="True" Margin="0,18,0,0">
        <TextBlock TextWrapping="Wrap" Text="Catch up after the laptop wakes from sleep, if the last backup is more than 6 days old"/>
      </CheckBox>
      <CheckBox x:Name="SSkip" IsChecked="True" Margin="0,10,0,0">
        <TextBlock TextWrapping="Wrap" Text="Don't close open WSL sessions - wait until WSL is idle (backs up anyway once 14 days overdue)"/>
      </CheckBox>

      <TextBlock Foreground="#6B7489" FontSize="11.5" TextWrapping="Wrap" Margin="0,16,0,0"
                 Text="Runs as you, only while you are signed in, hidden in the background. A run missed while the laptop was asleep or off starts as soon as it is available. You get a Windows notification when a backup finishes or fails."/>

      <DockPanel Margin="0,22,0,0" LastChildFill="False">
        <Button x:Name="SRemove" Content="Remove schedule" Style="{StaticResource DangerBtn}" DockPanel.Dock="Left"/>
        <Button x:Name="SSave" Content="Save schedule" Style="{StaticResource PrimaryBtn}" Margin="0" DockPanel.Dock="Right" MinWidth="130"/>
        <Button x:Name="SCancel" Content="Cancel" Style="{StaticResource ActionBtn}" DockPanel.Dock="Right"/>
      </DockPanel>
    </StackPanel>
  </Border>
</Window>
'@

function New-XamlWindow([string]$Xaml) {
    $Xaml = $Xaml.Replace('%%STYLES%%', $script:XamlStyles)
    $win = [Windows.Markup.XamlReader]::Parse($Xaml)
    $map = @{ Window = $win }
    foreach ($m in [regex]::Matches($Xaml, 'x:Name="([^"]+)"')) {
        $n = $m.Groups[1].Value
        $el = $win.FindName($n)
        if ($el) { $map[$n] = $el }
    }
    $map
}

function Get-Brush([string]$Hex) { (New-Object Windows.Media.BrushConverter).ConvertFromString($Hex) }

function Show-Message([string]$Text, [string]$Buttons = 'OK', [string]$Icon = 'Information') {
    [System.Windows.MessageBox]::Show($script:ui.Window, $Text, 'WSL Vault', $Buttons, $Icon)
}

function Add-UiLog([string]$Line, [string]$Level) {
    $msg = $Line
    if ($Line -match '^\d{4}-\d{2}-\d{2} (\d{2}:\d{2}:\d{2}) \[(\w+)\s*\] (.*)$') {
        $Level = $Matches[2]; $msg = '{0}  {1}' -f $Matches[1], $Matches[3]
    }
    $color = switch ($Level) {
        'OK' { '#34D399' } 'WARN' { '#FBBF24' } 'ERROR' { '#F87171' } 'STEP' { '#C4B5FD' } 'DEBUG' { '#5B6479' } default { '#C9D1E3' }
    }
    $p = New-Object Windows.Documents.Paragraph
    $p.Margin = New-Object Windows.Thickness(0)
    $run = New-Object Windows.Documents.Run($msg)
    $run.Foreground = Get-Brush $color
    if ($Level -eq 'STEP') { $run.FontWeight = 'SemiBold' }
    $p.Inlines.Add($run)
    $blocks = $script:ui.LogBox.Document.Blocks
    $blocks.Add($p)
    while ($blocks.Count -gt 600) { $blocks.Remove($blocks.FirstBlock) }
    $script:ui.LogBox.ScrollToEnd()
}

function Set-Status([string]$Text, [ValidateSet('Idle', 'Running', 'Ok', 'Fail')][string]$Kind = 'Idle') {
    $c = @{ Idle = @('#1A2030', '#9CA3AF'); Running = @('#0C3341', '#22D3EE'); Ok = @('#0D3326', '#34D399'); Fail = @('#3B1418', '#F87171') }[$Kind]
    $script:ui.StatusPill.Background = Get-Brush $c[0]
    $script:ui.StatusText.Foreground = Get-Brush $c[1]
    $script:ui.StatusText.Text = $Text
}

function Set-Busy([bool]$Busy) {
    $script:State.Busy = $Busy
    foreach ($b in 'BtnBackup', 'BtnRestore', 'BtnVerify', 'BtnDelete', 'BtnSchedule') { $script:ui[$b].IsEnabled = -not $Busy }
    $script:ui.Progress.IsIndeterminate = $Busy
    $script:ui.Progress.Visibility = if ($Busy) { 'Visible' } else { 'Hidden' }
}

function Update-View {
    $ui = $script:ui
    $sel = $null
    if ($ui.Grid.SelectedItem) { $sel = $ui.Grid.SelectedItem.FullName }
    $all = @(Get-BackupList -Dir $BackupDir)
    $ui.Grid.ItemsSource = $all
    if ($sel) { foreach ($i in $all) { if ($i.FullName -eq $sel) { $ui.Grid.SelectedItem = $i } } }
    $ui.EmptyState.Visibility = if ($all.Count) { 'Collapsed' } else { 'Visible' }
    $ui.LibPath.Text = $BackupDir

    $d = $script:State.Distro
    $mine = @($all | Where-Object { $_.Distro -eq $d })
    $ui.StatCount.Text = '{0} / {1}' -f $mine.Count, $Keep
    $ui.StatCountSub.Text = "for $d - oldest pruned automatically"

    $total = ($all | Measure-Object -Property SizeBytes -Sum).Sum
    if (-not $total) { $total = 0 }
    $ui.StatSize.Text = Format-Size $total
    $free = Get-FreeBytes $BackupDir
    $ui.StatSizeSub.Text = if ($free -ge 0) { '{0} free on {1}' -f (Format-Size $free), ([IO.Path]::GetPathRoot($BackupDir)) } else { '' }

    if ($mine.Count) {
        $latest = $mine[0]
        $days = ((Get-Date) - $latest.Created).TotalDays
        $ui.StatLast.Text = $latest.Age
        $ui.StatLast.Foreground = Get-Brush $(if ($days -lt 8) { '#34D399' } elseif ($days -lt 15) { '#FBBF24' } else { '#F87171' })
        $ui.StatLastSub.Text = $latest.CreatedText
    }
    else {
        $ui.StatLast.Text = 'Never'
        $ui.StatLast.Foreground = Get-Brush '#F87171'
        $ui.StatLastSub.Text = "no backups of $d yet"
    }

    $s = $null
    try { $s = Get-BackupSchedule } catch { }
    if ($s) {
        if ($s.NextRun) { $ui.StatSched.Text = ([datetime]$s.NextRun).ToString('ddd HH:mm') } else { $ui.StatSched.Text = $s.State }
        $wake = if ($s.Wake) { ' + after wake' } else { '' }
        $ui.StatSchedSub.Text = "Weekly, $($s.Day.Substring(0,3)) $($s.Time)$wake"
        $ui.StatSched.Foreground = Get-Brush '#FBBF24'
    }
    else {
        $ui.StatSched.Text = 'Off'
        $ui.StatSched.Foreground = Get-Brush '#6B7489'
        $ui.StatSchedSub.Text = 'click Schedule to automate'
    }
}

function Read-OpLog {
    $path = $script:State.OpLog
    if (-not $path -or -not (Test-Path -LiteralPath $path)) { return }
    $text = $null
    $fs = [IO.File]::Open($path, 'Open', 'Read', 'ReadWrite')
    try {
        if ($fs.Length -le $script:State.LogPos) { return }
        $len = [int]($fs.Length - $script:State.LogPos)
        $buf = New-Object byte[] $len
        [void]$fs.Seek($script:State.LogPos, 'Begin')
        $read = $fs.Read($buf, 0, $len)
        $lastNl = [Array]::LastIndexOf($buf, [byte]10, $read - 1)
        if ($lastNl -lt 0) { return }
        $text = [Text.Encoding]::UTF8.GetString($buf, 0, $lastNl + 1)
        $script:State.LogPos += $lastNl + 1
    }
    finally { $fs.Dispose() }
    foreach ($l in ($text -split "`r?`n")) { if ($l) { Add-UiLog $l 'INFO' } }
}

function Start-Op([string]$Title, [string]$Kind, [string]$ArgLine) {
    if ($script:State.Busy) { return }
    $uiLogDir = Join-Path $script:LogDir 'ui'
    New-Item -ItemType Directory -Force -Path $uiLogDir | Out-Null
    $opLog = Join-Path $uiLogDir ('{0}-{1}.log' -f $Kind.ToLower(), (Get-Date -Format 'yyyyMMdd-HHmmss'))
    [IO.File]::WriteAllText($opLog, '')

    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = $script:WinPS
    $psi.Arguments = '-NoProfile -NonInteractive -ExecutionPolicy Bypass -File "{0}" {1} -BackupDir "{2}" -Keep {3} -LogFile "{4}"' -f `
        $script:ScriptPath, $ArgLine, $BackupDir, $Keep, $opLog
    $psi.UseShellExecute = $false
    $psi.CreateNoWindow = $true

    $script:State.OpLog = $opLog
    $script:State.LogPos = 0
    $script:State.OpTitle = $Title
    $script:State.OpKind = $Kind
    $script:State.OpStart = Get-Date
    $script:State.Proc = [Diagnostics.Process]::Start($psi)

    Set-Busy $true
    Set-Status "Running: $Title" 'Running'
    $script:Timer.Start()
}

function Complete-Op {
    Read-OpLog
    $script:Timer.Stop()
    $code = $script:State.Proc.ExitCode
    $title = $script:State.OpTitle
    $script:ui.Elapsed.Text = '{0:hh\:mm\:ss}' -f ((Get-Date) - $script:State.OpStart)
    Set-Busy $false
    if ($code -eq 0) { Set-Status "$title - done" 'Ok' }
    elseif ($code -eq 3) { Set-Status 'Another backup/restore is already running' 'Fail' }
    else { Set-Status "$title - FAILED (see log)" 'Fail' }
    Update-View
}

function Show-RestoreDialog($Item) {
    $d = New-XamlWindow $script:RestoreXaml
    $d.Window.Owner = $script:ui.Window
    $existing = Get-WslDistro | Where-Object { $_.Name -eq $Item.Distro }
    $script:dlg = $d
    $script:dlgExisting = $existing
    $script:dlgItem = $Item
    $script:dlgResult = $null

    $d.RFile.Text = '{0}   |   {1}   |   {2}' -f $Item.Name, $Item.SizeText, $Item.CreatedText
    if ($existing) {
        $d.RReplace.Content = "Replace the current '$($Item.Distro)'"
        $d.RReplaceHint.Text = "Imported back into $($existing.BasePath). Default user and default-distro setting are kept."
    }
    else {
        $d.RReplace.Content = "Restore as '$($Item.Distro)' (not currently installed)"
        $d.RReplaceHint.Text = 'Re-creates the distribution under its original name.'
        $d.RSafety.IsChecked = $false
    }
    $d.RNewName.Text = "$($Item.Distro)-restored"

    $update = {
        $d = $script:dlg
        if ($d.RNew.IsChecked) {
            $d.RNewName.IsEnabled = $true
            $d.RSafety.IsEnabled = $false
            $d.RWarn.Visibility = 'Collapsed'
            $d.RLocation.Text = Join-Path $env:LOCALAPPDATA ('WSL\' + $d.RNewName.Text)
            $d.ROk.Content = 'Restore as new'
        }
        else {
            $d.RNewName.IsEnabled = $false
            if ($script:dlgExisting) {
                $d.RSafety.IsEnabled = $true
                $d.RWarn.Visibility = 'Visible'
                $d.RLocation.Text = $script:dlgExisting.BasePath
                $d.ROk.Content = 'Replace'
            }
            else {
                $d.RSafety.IsEnabled = $false
                $d.RWarn.Visibility = 'Collapsed'
                $d.RLocation.Text = Join-Path $env:LOCALAPPDATA ('WSL\' + $script:dlgItem.Distro)
                $d.ROk.Content = 'Restore'
            }
        }
    }
    & $update
    $script:dlgUpdate = $update
    $d.RReplace.Add_Checked({ & $script:dlgUpdate })
    $d.RNew.Add_Checked({ & $script:dlgUpdate })
    $d.RNewName.Add_TextChanged({ if ($script:dlg.RNew.IsChecked) { & $script:dlgUpdate } })
    $d.Root.Add_MouseLeftButtonDown({ $script:dlg.Window.DragMove() })
    $d.RCancel.Add_Click({ $script:dlg.Window.Close() })
    $d.RBrowse.Add_Click({
            $fb = New-Object System.Windows.Forms.FolderBrowserDialog
            $fb.Description = 'Folder that will hold the restored ext4.vhdx'
            if ($fb.ShowDialog() -eq 'OK') { $script:dlg.RLocation.Text = $fb.SelectedPath }
        })
    $d.ROk.Add_Click({
            $d = $script:dlg
            $loc = $d.RLocation.Text.Trim()
            if (-not $loc) { [System.Windows.MessageBox]::Show($d.Window, 'Choose an install location.', 'WSL Vault') | Out-Null; return }
            if ($d.RNew.IsChecked) {
                $n = $d.RNewName.Text.Trim()
                if ($n -notmatch '^[A-Za-z0-9._-]+$') {
                    [System.Windows.MessageBox]::Show($d.Window, 'Use only letters, digits, dot, dash and underscore in the name.', 'WSL Vault') | Out-Null; return
                }
                if (Get-WslDistro | Where-Object { $_.Name -eq $n }) {
                    [System.Windows.MessageBox]::Show($d.Window, "A distribution named '$n' already exists.", 'WSL Vault') | Out-Null; return
                }
                $script:dlgResult = @{ Mode = 'New'; Name = $n; Location = $loc; Safety = $false }
            }
            else {
                $n = $script:dlgItem.Distro
                if ($script:dlgExisting) {
                    $msg = "Permanently unregister '$n' and replace it with`n$($script:dlgItem.Name)?"
                    if (-not $d.RSafety.IsChecked) { $msg += "`n`nNo safety backup will be taken." }
                    $r = [System.Windows.MessageBox]::Show($d.Window, $msg, 'Confirm replace', 'YesNo', 'Warning')
                    if ($r -ne 'Yes') { return }
                }
                $script:dlgResult = @{ Mode = 'Replace'; Name = $n; Location = $loc; Safety = [bool]$d.RSafety.IsChecked }
            }
            $d.Window.Close()
        })
    [void]$d.Window.ShowDialog()
    $script:dlgResult
}

function Show-ScheduleDialog {
    $d = New-XamlWindow $script:ScheduleXaml
    $d.Window.Owner = $script:ui.Window
    $script:sdlg = $d
    $current = $null
    try { $current = Get-BackupSchedule } catch { }
    $day = 'Sunday'
    if ($current) {
        $day = $current.Day
        $d.STime.Text = $current.Time
        $d.SWake.IsChecked = $current.Wake
        $d.SSkip.IsChecked = $current.SkipInUse
        $next = if ($current.NextRun) { ([datetime]$current.NextRun).ToString('dddd dd MMM HH:mm') } else { 'n/a' }
        $last = if ($current.LastRun -and ([datetime]$current.LastRun).Year -gt 2000) { ([datetime]$current.LastRun).ToString('dd MMM HH:mm') + (' (result 0x{0:X})' -f $current.LastResult) } else { 'never' }
        $d.SState.Text = "Currently ON for '$($script:State.Distro)'. Next run: $next. Last run: $last."
    }
    else {
        $d.SState.Text = "Currently OFF. Backs up '$($script:State.Distro)' into $BackupDir, keeping the newest $Keep."
        $d.SRemove.IsEnabled = $false
    }
    foreach ($dw in @('Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday')) {
        $rb = New-Object System.Windows.Controls.RadioButton
        $rb.Style = $d.Window.FindResource('Chip')
        $rb.GroupName = 'days'
        $rb.Content = $dw.Substring(0, 3)
        $rb.Tag = $dw
        if ($dw -eq $day) { $rb.IsChecked = $true }
        [void]$d.SDays.Children.Add($rb)
    }
    $script:schedChanged = $false
    $d.Root.Add_MouseLeftButtonDown({ $script:sdlg.Window.DragMove() })
    $d.SCancel.Add_Click({ $script:sdlg.Window.Close() })
    $d.SRemove.Add_Click({
            try { Remove-BackupSchedule; $script:schedChanged = $true; $script:sdlg.Window.Close() }
            catch { [System.Windows.MessageBox]::Show($script:sdlg.Window, "Could not remove the task:`n$_", 'WSL Vault') | Out-Null }
        })
    $d.SSave.Add_Click({
            $d = $script:sdlg
            $t = $d.STime.Text.Trim()
            if ($t -notmatch '^([01]?\d|2[0-3]):[0-5]\d$') {
                [System.Windows.MessageBox]::Show($d.Window, 'Enter the time as HH:mm, for example 20:00.', 'WSL Vault') | Out-Null; return
            }
            $chosen = 'Sunday'
            foreach ($c in $d.SDays.Children) { if ($c.IsChecked) { $chosen = $c.Tag } }
            try {
                Install-BackupSchedule -Name $script:State.Distro -Dir $BackupDir -KeepCount $Keep -OnDay $chosen -AtTime $t `
                    -WakeTrigger ([bool]$d.SWake.IsChecked) -SkipWhenRunning ([bool]$d.SSkip.IsChecked)
                $script:schedChanged = $true
                $d.Window.Close()
            }
            catch { [System.Windows.MessageBox]::Show($d.Window, "Could not create the scheduled task:`n$_", 'WSL Vault') | Out-Null }
        })
    [void]$d.Window.ShowDialog()
    $script:schedChanged
}

function Show-Gui {
    if ([Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') {
        $exe = (Get-Process -Id $PID).Path
        Start-Process -FilePath $exe -ArgumentList ('-NoProfile -STA -ExecutionPolicy Bypass -File "{0}" -Distro "{1}" -BackupDir "{2}" -Keep {3}' -f $script:ScriptPath, $Distro, $BackupDir, $Keep)
        return
    }
    Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase, System.Windows.Forms

    $script:ui = New-XamlWindow $script:MainXaml
    $ui = $script:ui
    $script:State = @{ Distro = $Distro; Busy = $false; Proc = $null; OpLog = $null; LogPos = 0; OpStart = $null; OpTitle = ''; OpKind = '' }
    $ui.Version.Text = "v$script:ToolVersion"

    # Distribution chips
    $distros = @(Get-WslDistro)
    if ($distros.Count -and -not ($distros | Where-Object { $_.Name -eq $Distro })) {
        $def = $distros | Where-Object { $_.IsDefault } | Select-Object -First 1
        $script:State.Distro = if ($def) { $def.Name } else { $distros[0].Name }
    }
    foreach ($d in $distros) {
        $rb = New-Object System.Windows.Controls.RadioButton
        $rb.Style = $ui.Window.FindResource('Chip')
        $rb.GroupName = 'distro'
        $rb.Content = if ($d.IsDefault) { "$($d.Name)  (default)" } else { $d.Name }
        $rb.Tag = $d.Name
        $rb.ToolTip = "WSL$($d.Version)  -  $($d.BasePath)"
        if ($d.Name -eq $script:State.Distro) { $rb.IsChecked = $true }
        $rb.Add_Checked({ param($s, $e) $script:State.Distro = [string]$s.Tag; Update-View })
        [void]$ui.DistroPanel.Children.Add($rb)
    }
    if (-not $distros.Count) {
        $tb = New-Object System.Windows.Controls.TextBlock
        $tb.Text = 'No WSL distributions found for this user.'
        $tb.Foreground = Get-Brush '#FCA5A5'
        [void]$ui.DistroPanel.Children.Add($tb)
    }

    # Log sink so in-process actions show up in the activity panel
    $script:LogSink = { param($line, $level) Add-UiLog $line $level }

    # Timer that tails the child process log
    $script:Timer = New-Object System.Windows.Threading.DispatcherTimer
    $script:Timer.Interval = [TimeSpan]::FromMilliseconds(400)
    $script:Timer.Add_Tick({
            try {
                Read-OpLog
                $el = (Get-Date) - $script:State.OpStart
                $extra = ''
                if ($script:State.OpKind -eq 'Backup') {
                    $f = Get-ChildItem -LiteralPath $script:StagingDir -Filter '*.vhdx' -File -ErrorAction SilentlyContinue | Select-Object -First 1
                    if ($f) { $f.Refresh(); $extra = '{0} exported   ' -f (Format-Size $f.Length) }
                }
                $script:ui.Elapsed.Text = $extra + ('{0:hh\:mm\:ss}' -f $el)
                if ($script:State.Proc.HasExited) { Complete-Op }
            }
            catch { Add-UiLog "UI error: $_" 'ERROR' }
        })

    # Window chrome
    $ui.Header.Add_MouseLeftButtonDown({ $script:ui.Window.DragMove() })
    $ui.BtnMin.Add_Click({ $script:ui.Window.WindowState = 'Minimized' })
    $ui.BtnClose.Add_Click({ $script:ui.Window.Close() })
    $ui.Window.Add_Closing({
            param($s, $e)
            if ($script:State.Busy) {
                $r = Show-Message 'An operation is still running. It will carry on in the background if you close this window. Close anyway?' 'YesNo' 'Warning'
                if ($r -ne 'Yes') { $e.Cancel = $true }
            }
        })
    $ui.Window.Add_KeyDown({ param($s, $e) if ($e.Key -eq 'F5' -and -not $script:State.Busy) { Update-View } })

    # Actions
    $ui.BtnBackup.Add_Click({
            $d = $script:State.Distro
            $running = @(Get-RunningDistro)
            if ($running.Count) {
                $r = Show-Message ("WSL is running ({0}).`n`nA backup runs 'wsl --shutdown', which closes ALL open WSL terminals, VS Code remote sessions and Docker Desktop's WSL engine.`n`nContinue?" -f ($running -join ', ')) 'YesNo' 'Warning'
                if ($r -ne 'Yes') { return }
            }
            Start-Op "Backup $d" 'Backup' ('-Backup -Distro "{0}"' -f $d)
        })

    $ui.BtnVerify.Add_Click({
            $sel = $script:ui.Grid.SelectedItem
            if ($sel) { Start-Op "Verify $($sel.Name)" 'Verify' ('-Verify -File "{0}"' -f $sel.FullName); return }
            $n = @($script:ui.Grid.ItemsSource).Count
            if (-not $n) { return }
            $r = Show-Message "No backup selected. Verify all $n backups? (Hashing large files takes a while.)" 'YesNo' 'Question'
            if ($r -eq 'Yes') { Start-Op 'Verify all' 'Verify' '-Verify -All' }
        })

    $ui.BtnRestore.Add_Click({
            $sel = $script:ui.Grid.SelectedItem
            if (-not $sel) { Show-Message 'Select the backup to restore in the list first.' | Out-Null; return }
            if ($sel.Status -like 'CORRUPT*') { Show-Message 'This backup failed its integrity check and cannot be restored.' 'OK' 'Error' | Out-Null; return }
            $o = Show-RestoreDialog $sel
            if (-not $o) { return }
            $argLine = '-Restore -Force -File "{0}" -InstallLocation "{1}"' -f $sel.FullName, $o.Location.TrimEnd('\')
            if ($o.Mode -eq 'New') { $argLine += ' -NewName "{0}"' -f $o.Name }
            else {
                $argLine += ' -Distro "{0}"' -f $o.Name
                if ($o.Safety) { $argLine += ' -SafetyBackup' }
            }
            Start-Op "Restore $($o.Name)" 'Restore' $argLine
        })

    $ui.BtnDelete.Add_Click({
            $sel = $script:ui.Grid.SelectedItem
            if (-not $sel) { Show-Message 'Select a backup to delete first.' | Out-Null; return }
            $r = Show-Message "Delete $($sel.Name) ($($sel.SizeText))?`n`nThis cannot be undone (OneDrive keeps deleted files in its recycle bin for a while)." 'YesNo' 'Warning'
            if ($r -ne 'Yes') { return }
            try {
                Remove-Item -LiteralPath $sel.FullName -Force
                $m = Get-MetaPath $sel.FullName
                if (Test-Path -LiteralPath $m) { Remove-Item -LiteralPath $m -Force }
                Write-Log "Deleted $($sel.Name)" 'WARN'
            }
            catch { Write-Log "Delete failed: $_" 'ERROR' }
            Update-View
        })

    $ui.BtnFolder.Add_Click({
            New-Item -ItemType Directory -Force -Path $BackupDir | Out-Null
            Start-Process explorer.exe -ArgumentList "`"$BackupDir`""
        })
    $ui.BtnLogs.Add_Click({
            New-Item -ItemType Directory -Force -Path $script:LogDir | Out-Null
            Start-Process explorer.exe -ArgumentList "`"$script:LogDir`""
        })
    $ui.BtnRefresh.Add_Click({ Update-View })
    $ui.BtnSchedule.Add_Click({ if (Show-ScheduleDialog) { Update-View } })
    $ui.Grid.Add_MouseDoubleClick({
            $sel = $script:ui.Grid.SelectedItem
            if ($sel) { Start-Process explorer.exe -ArgumentList "/select,`"$($sel.FullName)`"" }
        })

    Update-View
    Add-UiLog (Format-LogLine "WSL Vault $script:ToolVersion ready. Backups: $BackupDir  |  keep $Keep per distro" 'STEP') 'STEP'
    $running = @(Get-RunningDistro)
    if ($running.Count) { Add-UiLog (Format-LogLine "Running now: $($running -join ', ')" 'INFO') 'INFO' }
    Set-Status 'Ready' 'Idle'

    [void]$ui.Window.ShowDialog()
}

# --------------------------------------------------------------------------------------------
#  Entry point (skipped when the script is dot-sourced)
# --------------------------------------------------------------------------------------------
if ($MyInvocation.InvocationName -eq '.') { return }

New-Item -ItemType Directory -Force -Path $script:LogDir | Out-Null
Clear-OldLogs

$mode = $PSCmdlet.ParameterSetName
if ($mode -eq 'Gui') { Show-Gui; exit 0 }

$exitCode = 0
$mutex = $null
try {
    if ($mode -in 'Backup', 'Restore', 'Verify') {
        $mutex = New-Object System.Threading.Mutex($false, 'Local\WslVaultBackup')
        $got = $false
        try { $got = $mutex.WaitOne(0) } catch [System.Threading.AbandonedMutexException] { $got = $true }
        if (-not $got) {
            $mutex = $null
            Write-Log 'Another WSL Vault backup/restore/verify is already running - exiting.' 'WARN'
            exit 3
        }
    }

    switch ($mode) {
        'Backup' {
            $r = Invoke-Backup -Name $Distro -Dir $BackupDir -KeepCount $Keep -OlderThanDays $IfOlderThanDays `
                -SkipWhenRunning:$SkipIfRunning -OverdueDays $ForceAfterDays
            if ($Notify -and $r.Result -eq 'BackedUp') {
                Send-Notification 'WSL backup complete' ('{0} - {1} in {2:hh\:mm\:ss}' -f (Split-Path $r.File -Leaf), (Format-Size $r.Size), $r.Duration)
            }
        }
        'List' {
            $items = @(Get-BackupList -Dir $BackupDir)
            if (-not $items.Count) { Write-Host "No backups in $BackupDir" }
            else { $items | Format-Table Name, Distro, @{ n = 'Created'; e = { $_.CreatedText } }, Age, @{ n = 'Size'; e = { $_.SizeText }; a = 'Right' }, Where, Status -AutoSize }
        }
        'Status' {
            Write-Host "`nWSL Vault $script:ToolVersion   backups: $BackupDir   keep: $Keep`n" -ForegroundColor Cyan
            Get-WslDistro | Format-Table Name, Version, IsDefault, @{ n = 'Disk'; e = { if (Test-Path -LiteralPath $_.VhdPath) { Format-Size (Get-Item -LiteralPath $_.VhdPath).Length } } }, BasePath -AutoSize
            $items = @(Get-BackupList -Dir $BackupDir)
            $total = ($items | Measure-Object SizeBytes -Sum).Sum
            Write-Host ("Backups: {0} ({1})" -f $items.Count, (Format-Size ([double]$total)))
            if ($items.Count) { Write-Host ("Newest : {0} ({1})" -f $items[0].Name, $items[0].Age) }
            $s = Get-BackupSchedule
            if ($s) { Write-Host ("Schedule: {0} at {1}{2}; next run {3}; state {4}" -f $s.Day, $s.Time, $(if ($s.Wake) { ' + after wake' } else { '' }), $s.NextRun, $s.State) }
            else { Write-Host 'Schedule: not installed (use -InstallSchedule)' }
            Write-Host "Log     : $script:MainLog`n"
        }
        'Verify' {
            $targets = @()
            if ($File) { $targets = @((Resolve-Path -LiteralPath $File).Path) }
            elseif ($All) { $targets = @(Get-BackupList -Dir $BackupDir | ForEach-Object { $_.FullName }) }
            else { $targets = @(Get-BackupList -Dir $BackupDir -ForDistro $Distro | Select-Object -First 1 | ForEach-Object { $_.FullName }) }
            if (-not $targets.Count) { throw 'No backups found to verify.' }
            $bad = 0
            foreach ($t in $targets) { if ((Invoke-Verify -Path $t).Result -eq 'Mismatch') { $bad++ } }
            if ($bad) { Write-Log "$bad of $($targets.Count) backups FAILED verification." 'ERROR'; $exitCode = 1 }
            else { Write-Log "All $($targets.Count) backup(s) verified." 'OK' }
        }
        'Restore' {
            if (-not $File) {
                $newest = @(Get-BackupList -Dir $BackupDir -ForDistro $Distro) | Select-Object -First 1
                if (-not $newest) { throw "No backups of '$Distro' found in $BackupDir." }
                $File = $newest.FullName
                Write-Log "No -File given; using the newest backup: $($newest.Name)"
            }
            $r = Invoke-Restore -Path $File -Target $Distro -AsNewName $NewName -Location $InstallLocation `
                -WithSafetyBackup:$SafetyBackup -Confirmed:$Force -Dir $BackupDir -KeepCount $Keep
            if ($Notify) { Send-Notification 'WSL restore complete' "'$($r.Distro)' restored to $($r.Location)" }
        }
        'Schedule' {
            Install-BackupSchedule -Name $Distro -Dir $BackupDir -KeepCount $Keep -OnDay $Day -AtTime $At `
                -WakeTrigger (-not $NoWakeTrigger) -SkipWhenRunning ([bool]$SkipIfRunning -or -not $PSBoundParameters.ContainsKey('SkipIfRunning'))
        }
        'Unschedule' { Remove-BackupSchedule }
        'Shortcut' { New-VaultShortcut }
    }
}
catch {
    Write-Log "$($_.Exception.Message)" 'ERROR'
    if ($Notify) { Send-Notification "WSL $($mode.ToLower()) FAILED" $_.Exception.Message 'Error' }
    $exitCode = 1
}
finally {
    if ($mutex) { try { $mutex.ReleaseMutex() } catch { }; $mutex.Dispose() }
}
exit $exitCode
