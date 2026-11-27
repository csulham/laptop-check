#requires -Version 5.1
<#
.SYNOPSIS
    Used-laptop pre-purchase check. Read-only: it does not change anything on the laptop.

.DESCRIPTION
    Collects hardware identity, battery wear, disk health (SMART), ownership / corporate-lock
    status, device errors, crash and hardware-error history, and runs a short CPU load test
    to spot thermal throttling. Writes an HTML report (which also contains interactive
    keyboard, screen, speaker, camera/mic and touchpad tests) into a Reports folder next to
    this script - e.g. on your USB stick - and opens it.

    Run it as Administrator for full results (disk SMART counters, TPM, BitLocker detail).
    The included Run-LaptopCheck.bat does that for you.

.PARAMETER OutputDir
    Folder for the report. Default: "Reports" next to this script.
.PARAMETER StressSeconds
    Length of the CPU load test in seconds (default 45).
.PARAMETER SkipStress
    Skip the CPU load test.
.PARAMETER NoOpen
    Do not open the report when done.
#>
[CmdletBinding()]
param(
    [string]$OutputDir,
    [ValidateRange(10, 600)][int]$StressSeconds = 45,
    [switch]$SkipStress,
    [switch]$NoOpen
)

# NOTE: keep this file pure ASCII. Windows PowerShell 5.1 reads BOM-less scripts as ANSI.

$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
$Inv = [Globalization.CultureInfo]::InvariantCulture
$Started = Get-Date
$Stamp = $Started.ToString('yyyyMMdd-HHmmss')

$Findings = New-Object System.Collections.Generic.List[object]
$Sections = New-Object System.Collections.Generic.List[object]
$Ctx = @{
    IsLaptop = $true; OnBattery = $false; Manufacturer = ''; Model = ''; Serial = ''
    Tpm2 = $null; Uefi = $null; SecureBoot = $null; IsWin10 = $false; InstallDate = $null
}
$IsAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole(
    [Security.Principal.WindowsBuiltInRole]::Administrator)

# ------------------------------------------------------------------ helpers

function Q([scriptblock]$Block) { try { & $Block } catch { $null } }

function Add-Finding([ValidateSet('bad', 'warn', 'info', 'good')][string]$Level, [string]$Area, [string]$Text) {
    $script:Findings.Add([pscustomobject]@{ Level = $Level; Area = $Area; Text = $Text })
}

function Add-Section([string]$Id, [string]$Title, [string]$Html) {
    $script:Sections.Add([pscustomobject]@{ Id = $Id; Title = $Title; Html = $Html })
}

function Invoke-Check([string]$Title, [string]$Id, [scriptblock]$Body) {
    Write-Host ('[*] ' + $Title + '...') -ForegroundColor Cyan
    try { & $Body }
    catch {
        $msg = $_.Exception.Message
        Write-Host ('    check failed: ' + $msg) -ForegroundColor Yellow
        Add-Section $Id $Title ('<p class="muted">This check failed: ' + (HtmlEncode $msg) + '</p>')
        Add-Finding info $Title ('Check could not complete: ' + $msg)
    }
}

function RawHtml([string]$s) { $o = [pscustomobject]@{ Raw = $s }; $o.PSObject.TypeNames.Insert(0, 'LC.RawHtml'); $o }

function HtmlEncode($v) {
    if ($null -eq $v) { return '' }
    if ($v.PSObject.TypeNames -contains 'LC.RawHtml') { return [string]$v.Raw }
    [System.Net.WebUtility]::HtmlEncode([string]$v)
}

function Badge([string]$Level, [string]$Text) { RawHtml ('<span class="b ' + $Level + '">' + (HtmlEncode $Text) + '</span>') }

function KvTable($Dict) {
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('<table class="kv">')
    foreach ($k in $Dict.Keys) {
        [void]$sb.Append('<tr><th>' + (HtmlEncode $k) + '</th><td>' + (HtmlEncode $Dict[$k]) + '</td></tr>')
    }
    [void]$sb.Append('</table>')
    $sb.ToString()
}

function GridTable($Rows, [string[]]$Cols, [string]$Empty = 'None found.') {
    $Rows = @($Rows | Where-Object { $null -ne $_ })
    if ($Rows.Count -eq 0) { return '<p class="muted">' + (HtmlEncode $Empty) + '</p>' }
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('<div class="tw"><table class="grid"><tr>')
    foreach ($c in $Cols) { [void]$sb.Append('<th>' + (HtmlEncode $c) + '</th>') }
    [void]$sb.Append('</tr>')
    foreach ($r in $Rows) {
        [void]$sb.Append('<tr>')
        foreach ($c in $Cols) { [void]$sb.Append('<td>' + (HtmlEncode $r.$c) + '</td>') }
        [void]$sb.Append('</tr>')
    }
    [void]$sb.Append('</table></div>')
    $sb.ToString()
}

function Fmt([string]$Format, [object[]]$Values) { [string]::Format($Inv, $Format, $Values) }

function SizeGB($Bytes) {
    if (-not $Bytes) { return '' }
    $gb = [double]$Bytes / 1e9   # decimal GB, matches how drives are advertised
    if ($gb -ge 1000) { return Fmt '{0:0.00} TB' ($gb / 1000) }
    Fmt '{0:0} GB' $gb
}

function Note([string]$Html) { '<p class="note">' + $Html + '</p>' }

function Sparkline($Values, [double]$RefValue, [string]$RefLabel) {
    $vals = @($Values | ForEach-Object { [double]$_ })
    if ($vals.Count -lt 2) { return '' }
    $w = 700; $h = 160; $px = 50; $py = 16
    $max = [Math]::Max(($vals | Measure-Object -Maximum).Maximum, $RefValue) * 1.12
    if ($max -le 0) { $max = 1 }
    $pts = for ($i = 0; $i -lt $vals.Count; $i++) {
        $x = $px + ($w - $px - 10) * $i / ($vals.Count - 1)
        $y = $h - $py - ($h - 2 * $py) * $vals[$i] / $max
        Fmt '{0:0.0},{1:0.0}' $x, $y
    }
    $ry = $h - $py - ($h - 2 * $py) * $RefValue / $max
    $topLabel = Fmt '{0:0}' $max
    $refY = Fmt '{0:0.0}' $ry
    '<svg class="spark" viewBox="0 0 ' + $w + ' ' + $h + '" preserveAspectRatio="none" role="img" aria-label="CPU speed over time">' +
    '<line x1="' + $px + '" x2="' + $w + '" y1="' + $refY + '" y2="' + $refY + '" class="ref"/>' +
    '<text x="4" y="' + $refY + '" class="lbl">' + (HtmlEncode $RefLabel) + '</text>' +
    '<text x="4" y="14" class="lbl">' + $topLabel + '</text>' +
    '<polyline points="' + ($pts -join ' ') + '" class="line"/></svg>'
}

# ------------------------------------------------------------------ output folder

if (-not $OutputDir) {
    $base = $PSScriptRoot
    if (-not $base) { $base = (Get-Location).Path }
    $OutputDir = Join-Path $base 'Reports'
}
try { New-Item -ItemType Directory -Force -Path $OutputDir | Out-Null; $probe = Join-Path $OutputDir '.write-test'; Set-Content $probe 'x'; Remove-Item $probe }
catch {
    $OutputDir = Join-Path $env:TEMP 'LaptopCheck-Reports'
    New-Item -ItemType Directory -Force -Path $OutputDir | Out-Null
}

Write-Host ''
Write-Host '  Used Laptop Check  (read-only - nothing on this PC is changed)' -ForegroundColor White
if (-not $IsAdmin) { Write-Host '  Not running as Administrator: disk SMART, TPM and BitLocker details will be limited.' -ForegroundColor Yellow }
Write-Host ''

# ================================================================== CHECKS

Invoke-Check 'System and Windows' 'system' {
    $cs = Get-CimInstance Win32_ComputerSystem
    $csp = Get-CimInstance Win32_ComputerSystemProduct
    $bios = Get-CimInstance Win32_BIOS
    $os = Get-CimInstance Win32_OperatingSystem
    $encl = @(Get-CimInstance Win32_SystemEnclosure)[0]
    $cv = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion'

    $portableTypes = 8, 9, 10, 11, 12, 14, 18, 21, 30, 31, 32
    $isLaptop = ($cs.PCSystemType -eq 2)
    foreach ($t in @($encl.ChassisTypes)) { if ($portableTypes -contains [int]$t) { $isLaptop = $true } }
    $Ctx.IsLaptop = $isLaptop

    $mfr = ([string]$cs.Manufacturer).Trim()
    $model = ([string]$cs.Model).Trim()
    $friendly = ([string]$csp.Version).Trim()
    if ($friendly -match '^(None|Not Specified|To be filled.*|System Version|Default string|)$') { $friendly = '' }
    $family = ([string]$cs.SystemFamily).Trim()
    $Ctx.Manufacturer = $mfr
    $Ctx.Model = $model
    if ($mfr -match 'lenovo' -and $friendly) { $Ctx.Model = "$friendly ($model)" }

    $serial = ([string]$bios.SerialNumber).Trim()
    $Ctx.Serial = $serial
    if ($serial -match '^(|0+|1234567890?|To be filled.*|Default string|System Serial Number|Chassis Serial Number|None|N/A|Not Applicable|Not Specified|OEM)$') {
        Add-Finding warn 'Identity' 'The BIOS serial number is blank or a placeholder. That can happen after a motherboard replacement, and it means you cannot look up warranty or stolen status by serial.'
    } else {
        Add-Finding info 'Identity' "Serial number is $serial. Check that it matches the sticker on the bottom of the laptop, and look it up on the manufacturer's warranty page to see the original configuration and warranty."
    }

    $installDate = $os.InstallDate
    $Ctx.InstallDate = $installDate
    $daysInstalled = [int]((Get-Date) - $installDate).TotalDays
    $uptime = (Get-Date) - $os.LastBootUpTime
    $build = [int]$os.BuildNumber
    $Ctx.IsWin10 = ($build -lt 22000)

    if ($Ctx.IsWin10) {
        Add-Finding warn 'Windows' 'Windows 10 is out of support (security updates ended October 2025). Check below whether this laptop meets the Windows 11 basics (TPM 2.0, UEFI, Secure Boot) and that its CPU is on Microsoft''s supported list.'
    }
    if ($daysInstalled -le 30) {
        Add-Finding info 'Windows' "Windows was installed or reset $daysInstalled day(s) ago. That's normal for a resale, but it means the crash and error history in this report only covers that short period."
    }

    # Activation
    $lic = Q { Get-CimInstance SoftwareLicensingProduct -Filter "ApplicationID='55c92734-d682-4d71-983e-d6ec3f16059f' AND PartialProductKey IS NOT NULL" | Select-Object -First 1 }
    $licMap = @{ 0 = 'Unlicensed'; 1 = 'Activated'; 2 = 'Initial grace period'; 3 = 'Additional grace period'; 4 = 'Non-genuine grace period'; 5 = 'Not activated (notification mode)'; 6 = 'Extended grace period' }
    $channel = ''
    if ($lic -and ([string]$lic.Description) -match '(\w+) channel') { $channel = $matches[1] }
    $activation = 'Unknown'
    if ($lic) {
        $activation = $licMap[[int]$lic.LicenseStatus]
        if ($channel) { $activation += " ($channel license)" }
        if ([int]$lic.LicenseStatus -ne 1) {
            Add-Finding warn 'Windows' ("Windows is not activated (status: {0})." -f $licMap[[int]$lic.LicenseStatus])
        } elseif ($channel -match 'KMS' -and -not $cs.PartOfDomain) {
            Add-Finding warn 'Windows' 'Windows is activated with a KMS volume license. That is normal on company PCs, but on a personal laptop it often means an unofficial activation tool was used. After a clean reset it will depend on the embedded key (see below).'
        } else {
            Add-Finding good 'Windows' 'Windows is activated.'
        }
    }
    $sls = Q { Get-CimInstance SoftwareLicensingService }
    $oemKey = [string]$sls.OA3xOriginalProductKey
    $oemDesc = [string]$sls.OA3xOriginalProductKeyDescription
    $oemText = 'None'
    if ($oemKey) {
        $oemText = 'Present (ends in ' + $oemKey.Substring([Math]::Max(0, $oemKey.Length - 5)) + ')'
        if ($oemDesc) { $oemText += ' - ' + $oemDesc }
        Add-Finding good 'Windows' 'A Windows key is embedded in the firmware, so a clean reinstall will activate by itself.'
    } else {
        Add-Finding info 'Windows' 'There is no Windows key in the firmware. After a reinstall, activation depends on a digital license tied to this hardware (usually works) or a key from the seller.'
    }

    $friendlyNames = @($friendly, $family) | Where-Object { $_ } | Select-Object -Unique
    $winText = Fmt '{0} {1} (build {2}.{3})' $os.Caption, $cv.DisplayVersion, $os.BuildNumber, $cv.UBR
    $biosText = Fmt '{0} ({1:yyyy-MM-dd})' $bios.SMBIOSBIOSVersion, $bios.ReleaseDate
    $installText = Fmt '{0:yyyy-MM-dd} ({1} days ago)' $installDate, $daysInstalled
    $uptimeText = Fmt '{0:yyyy-MM-dd HH:mm} (up {1}d {2}h {3}m)' $os.LastBootUpTime, $uptime.Days, $uptime.Hours, $uptime.Minutes
    $chassis = 'Desktop / other'
    if ($isLaptop) { $chassis = 'Portable (laptop / tablet)' }

    $t = [ordered]@{
        'Manufacturer'          = $mfr
        'Model'                 = $model
        'Product name / family' = ($friendlyNames -join ' / ')
        'SKU'                   = $cs.SystemSKUNumber
        'Serial number'         = $serial
        'Chassis'               = $chassis
        'BIOS / firmware'       = $biosText
        'Windows'               = $winText
        'Activation'            = $activation
        'Embedded Windows key'  = $oemText
        'Windows installed'     = $installText
        'Last boot'             = $uptimeText
        'Registered owner'      = (@($cv.RegisteredOwner, $cv.RegisteredOrganization) | Where-Object { $_ }) -join ' / '
    }
    Add-Section 'system' 'System and Windows' (KvTable $t)
}

Invoke-Check 'Battery' 'battery' {
    $html = ''
    $wmiBatt = @(Get-CimInstance Win32_Battery)
    Add-Type -AssemblyName System.Windows.Forms
    $ps = [System.Windows.Forms.SystemInformation]::PowerStatus
    $Ctx.OnBattery = ($ps.PowerLineStatus -eq 'Offline')
    $bs = Q { @(Get-CimInstance -Namespace root\wmi -ClassName BatteryStatus)[0] }

    if ($wmiBatt.Count -eq 0) {
        if ($Ctx.IsLaptop) { Add-Finding bad 'Battery' 'No battery detected. The battery may be dead, unplugged inside, or missing.' }
        Add-Section 'battery' 'Battery' '<p>No battery detected.</p>'
        return
    }

    $chargeState = 'Unknown'
    if ($bs) {
        if ($bs.Charging) { $chargeState = 'Charging' }
        elseif ($bs.Discharging) { $chargeState = 'Discharging (on battery)' }
        elseif ($bs.PowerOnline) { $chargeState = 'Plugged in, not charging' }
    }
    $pct = [int]$wmiBatt[0].EstimatedChargeRemaining
    $live = [ordered]@{
        'Power source' = [string]$ps.PowerLineStatus -replace 'Online', 'Charger connected' -replace 'Offline', 'Running on battery'
        'Charge level' = "$pct %"
        'State'        = $chargeState
    }
    if ($bs -and $bs.PowerOnline -and -not $bs.Charging -and $pct -lt 95) {
        Add-Finding warn 'Battery' "Charger is connected but the battery isn't charging (at $pct %). Some laptops have a battery-care setting that stops charging at 60-80 %; otherwise suspect the charger, charging port, or battery."
    }

    # powercfg battery report: design vs full-charge capacity and cycle count
    $xmlPath = Join-Path $env:TEMP ("lc-battery-$Stamp.xml")
    $htmlName = "battery-report_$Stamp.html"
    & powercfg.exe /batteryreport /xml /output "$xmlPath" | Out-Null
    & powercfg.exe /batteryreport /output (Join-Path $OutputDir $htmlName) | Out-Null
    [xml]$br = Get-Content -LiteralPath $xmlPath -Raw
    Remove-Item -LiteralPath $xmlPath -ErrorAction SilentlyContinue

    $rows = @()
    foreach ($b in @($br.BatteryReport.Batteries.Battery)) {
        if (-not $b -or -not $b.DesignCapacity) { continue }
        $design = [double]$b.DesignCapacity
        $full = [double]$b.FullChargeCapacity
        $cycles = [string]$b.CycleCount
        $health = $null
        if ($design -gt 0) { $health = [Math]::Round(100 * $full / $design, 0) }
        $level = 'good'
        if ($null -ne $health) {
            if ($health -lt 50) { $level = 'bad' } elseif ($health -lt 80) { $level = 'warn' }
            $msg = "Battery holds $health % of its original capacity"
            if ($cycles -and [int]$cycles -gt 0) { $msg += " after $cycles charge cycles" }
            switch ($level) {
                'bad'  { Add-Finding bad 'Battery' "$msg. Expect short runtime; budget for a replacement battery." }
                'warn' { Add-Finding warn 'Battery' "$msg. That is noticeable wear; worth negotiating on price." }
                default { Add-Finding good 'Battery' "$msg." }
            }
        }
        if ($cycles -and [int]$cycles -ge 800) {
            Add-Finding warn 'Battery' "Battery has $cycles charge cycles. Most laptop batteries are rated for roughly 300-1000."
        }
        $hlabel = 'n/a'
        if ($null -ne $health) { $hlabel = "$health %" }
        if (-not $cycles -or $cycles -eq '0') { $cycles = 'not reported' }
        $rows += [pscustomobject]@{
            'Battery'         = (@($b.Id, $b.Manufacturer) | Where-Object { $_ }) -join ' / '
            'Chemistry'       = $b.Chemistry
            'Design capacity' = Fmt '{0:N0} mWh' $design
            'Full charge now' = Fmt '{0:N0} mWh' $full
            'Health'          = (Badge $level $hlabel)
            'Cycle count'     = $cycles
        }
    }

    $html += KvTable $live
    $html += GridTable $rows @('Battery', 'Chemistry', 'Design capacity', 'Full charge now', 'Health', 'Cycle count') 'Windows could not read battery capacity details.'
    $html += Note ('Windows'' full battery report, with capacity history and recent usage, was saved as <a href="' + $htmlName + '">' + $htmlName + '</a>. Also try unplugging the charger: the laptop should keep running and the percentage should drop slowly, not plunge.')
    Add-Section 'battery' 'Battery' $html
}

Invoke-Check 'Storage and SMART' 'storage' {
    $html = ''
    $rows = @()
    $disks = @(Get-PhysicalDisk | Sort-Object { [int]$_.DeviceId })
    $fp = Q { @(Get-CimInstance -Namespace root\wmi -ClassName MSStorageDriver_FailurePredictStatus) }
    $smartLimited = $false

    foreach ($d in $disks) {
        $rc = Q { $d | Get-StorageReliabilityCounter }
        if (-not $rc) { $smartLimited = $true }
        $isUsb = ([string]$d.BusType -eq 'USB')
        $name = ([string]$d.FriendlyName).Trim()
        $media = [string]$d.MediaType
        if ($media -eq 'Unspecified' -and [string]$d.BusType -eq 'NVMe') { $media = 'SSD' }

        $health = [string]$d.HealthStatus
        $hl = 'good'
        if ($health -ne 'Healthy') { $hl = 'bad' }
        if (-not $isUsb) {
            if ($health -ne 'Healthy') { Add-Finding bad 'Storage' "Drive '$name' reports health status '$health'. Treat this drive as failing." }
            if ($media -eq 'HDD') { Add-Finding warn 'Storage' "'$name' is a mechanical hard drive. It will feel slow next to an SSD; also listen for clicking or grinding." }
        }

        $wear = ''; $temp = ''; $poh = ''; $errs = ''
        if ($rc) {
            if ($null -ne $rc.Wear) {
                $wear = "$($rc.Wear) % used"
                if (-not $isUsb) {
                    if ($rc.Wear -ge 90) { Add-Finding bad 'Storage' "SSD '$name' has used $($rc.Wear) % of its rated write endurance. It is near end of life." }
                    elseif ($rc.Wear -ge 60) { Add-Finding warn 'Storage' "SSD '$name' has used $($rc.Wear) % of its rated write endurance." }
                    else { Add-Finding good 'Storage' "SSD '$name' wear is $($rc.Wear) % of rated endurance." }
                }
            }
            if ($rc.Temperature) {
                $temp = "$($rc.Temperature) C"
                if ($rc.TemperatureMax) { $temp += " (max $($rc.TemperatureMax) C)" }
                if (-not $isUsb -and $rc.Temperature -ge 70) { Add-Finding warn 'Storage' "Drive '$name' is running hot: $($rc.Temperature) C." }
            }
            if ($rc.PowerOnHours) {
                $poh = Fmt '{0:N0} h' ([double]$rc.PowerOnHours)
                if (-not $isUsb) {
                    $yrs = [Math]::Round($rc.PowerOnHours / (8 * 365), 1)
                    Add-Finding info 'Storage' (Fmt "Drive '{0}' has {1:N0} power-on hours. That's about {2} years at 8 hours a day." $name, ([double]$rc.PowerOnHours), $yrs)
                }
            }
            $unc = [int64]$rc.ReadErrorsUncorrected + [int64]$rc.WriteErrorsUncorrected
            $errs = [string]$unc
            if (-not $isUsb -and $unc -gt 0) { Add-Finding bad 'Storage' "Drive '$name' has $unc uncorrectable read/write errors. Data on it is at risk." }
        } else {
            $wear = 'needs admin'
        }

        $usbNote = ''
        if ($isUsb) { $usbNote = ' (USB - probably your stick)' }
        $rows += [pscustomobject]@{
            'Drive'             = $name + $usbNote
            'Type'              = "$media / $($d.BusType)"
            'Size'              = SizeGB $d.Size
            'Health'            = (Badge $hl $health)
            'Wear'              = $wear
            'Temperature'       = $temp
            'Power-on'          = $poh
            'Uncorrected errors'= $errs
        }
    }

    foreach ($f in @($fp)) {
        if ($f -and $f.PredictFailure) { Add-Finding bad 'Storage' 'A drive is reporting a SMART failure prediction. It is likely to fail soon.' }
    }
    if ($smartLimited -and -not $IsAdmin) {
        Add-Finding info 'Storage' 'Disk wear, temperature and error counters need Administrator rights. Re-run with Run-LaptopCheck.bat to see them, or use CrystalDiskInfo.'
    }

    $vols = @(Get-CimInstance Win32_LogicalDisk -Filter 'DriveType=3') | ForEach-Object {
        $pctFree = ''
        if ($_.Size) { $pctFree = Fmt '{0:0} %' (100 * $_.FreeSpace / $_.Size) }
        [pscustomobject]@{ 'Volume' = $_.DeviceID; 'Label' = $_.VolumeName; 'File system' = $_.FileSystem; 'Size' = (SizeGB $_.Size); 'Free' = (SizeGB $_.FreeSpace); 'Free %' = $pctFree }
    }

    $html += GridTable $rows @('Drive', 'Type', 'Size', 'Health', 'Wear', 'Temperature', 'Power-on', 'Uncorrected errors')
    $html += '<h4>Volumes</h4>' + (GridTable $vols @('Volume', 'Label', 'File system', 'Size', 'Free', 'Free %'))
    $html += Note 'Check that the drive size matches what the listing promised. "Wear" is the SSD''s own estimate of used write endurance (0 % = new).'
    Add-Section 'storage' 'Storage' $html
}

Invoke-Check 'CPU and memory' 'cpumem' {
    $cpu = @(Get-CimInstance Win32_Processor)[0]
    $cs = Get-CimInstance Win32_ComputerSystem
    $mods = @(Get-CimInstance Win32_PhysicalMemory)
    $arr = Q { @(Get-CimInstance Win32_PhysicalMemoryArray)[0] }
    $totalGB = [Math]::Round(($mods | Measure-Object Capacity -Sum).Sum / 1GB, 0)
    if (-not $totalGB) { $totalGB = [Math]::Round($cs.TotalPhysicalMemory / 1GB, 0) }
    $visibleGB = [Math]::Round($cs.TotalPhysicalMemory / 1GB, 1)

    $c = [ordered]@{
        'Processor'           = ([string]$cpu.Name).Trim()
        'Cores / threads'     = "$($cpu.NumberOfCores) / $($cpu.NumberOfLogicalProcessors)"
        'Base clock'          = "$($cpu.MaxClockSpeed) MHz"
        'Installed RAM'       = "$totalGB GB ($visibleGB GB usable by Windows)"
        'Memory slots'        = ''
    }
    if ($arr -and $arr.MemoryDevices) { $c['Memory slots'] = "$($mods.Count) used of $($arr.MemoryDevices) reported" } else { $c.Remove('Memory slots') }

    $ffMap = @{ 0 = 'Unknown / onboard'; 8 = 'DIMM'; 12 = 'SODIMM (removable)'; 21 = 'BGA (soldered)'; 22 = 'FBGA (soldered)'; 23 = 'LGA' }
    $rows = foreach ($m in $mods) {
        $ff = $ffMap[[int]$m.FormFactor]
        if (-not $ff) { $ff = "Form factor $($m.FormFactor)" }
        $speed = $m.ConfiguredClockSpeed
        if (-not $speed) { $speed = $m.Speed }
        [pscustomobject]@{
            'Slot' = (@($m.DeviceLocator, $m.BankLabel) | Where-Object { $_ }) -join ' / '
            'Size' = "$([Math]::Round($m.Capacity / 1GB, 0)) GB"
            'Speed' = "$speed MT/s"
            'Type' = $ff
            'Maker' = ([string]$m.Manufacturer).Trim()
            'Part number' = ([string]$m.PartNumber).Trim()
        }
    }

    if ($totalGB -lt 4) { Add-Finding bad 'Memory' "Only $totalGB GB of RAM. That is too little for current Windows." }
    elseif ($totalGB -lt 8) { Add-Finding warn 'Memory' "Only $totalGB GB of RAM. Windows 11 with a browser will feel slow; 16 GB is comfortable." }
    else { Add-Finding good 'Memory' "$totalGB GB of RAM installed." }
    if ($arr -and $arr.MemoryDevices -gt $mods.Count -and $mods.Count -gt 0) {
        Add-Finding info 'Memory' "$($arr.MemoryDevices - $mods.Count) memory slot(s) appear empty, so RAM may be upgradeable. Firmware sometimes over-reports slots, so check the model's spec sheet."
    }

    $html = KvTable $c
    $html += '<h4>Memory modules</h4>' + (GridTable $rows @('Slot', 'Size', 'Speed', 'Type', 'Maker', 'Part number'))
    $html += Note 'To test the RAM itself, run Windows Memory Diagnostic (<code>mdsched.exe</code>, needs a restart) or MemTest86 from a USB stick.'
    Add-Section 'cpumem' 'CPU and memory' $html
}

Invoke-Check 'Ownership, management and security' 'security' {
    $html = ''
    $cs = Get-CimInstance Win32_ComputerSystem

    # --- Entra ID / domain / workplace join
    $ds = @{}
    $dsOut = Q { & dsregcmd.exe /status 2>$null }
    foreach ($line in @($dsOut)) {
        if ([string]$line -match '^\s*([A-Za-z]+)\s*:\s*(.+?)\s*$') { if (-not $ds.ContainsKey($matches[1])) { $ds[$matches[1]] = $matches[2] } }
    }
    $aad = ($ds['AzureAdJoined'] -eq 'YES')
    $dom = [bool]$cs.PartOfDomain
    $wpj = ($ds['WorkplaceJoined'] -eq 'YES')
    $tenant = $ds['TenantName']
    if ($aad) { Add-Finding bad 'Ownership' ("Joined to an organization's Microsoft Entra ID (Azure AD)" + $(if ($tenant) { ": $tenant" } else { '' }) + '. It is a company-managed device, and the organization must release it.') }
    if ($dom) { Add-Finding bad 'Ownership' "Joined to a corporate domain ($($cs.Domain)). This is a company device; make sure the seller can legitimately sell it." }
    if ($wpj -and -not $aad) { Add-Finding info 'Ownership' 'A work or school account is registered on this PC. A full reset will remove it.' }

    # --- MDM enrollment (Intune etc.)
    $mdm = @()
    foreach ($k in @(Q { Get-ChildItem 'HKLM:\SOFTWARE\Microsoft\Enrollments' })) {
        $p = Q { Get-ItemProperty $k.PSPath }
        if ($p -and $p.ProviderID) {
            $mdm += [pscustomobject]@{ 'Provider' = $p.ProviderID; 'Account' = $p.UPN; 'Enrollment type' = $p.EnrollmentType; 'State' = $p.EnrollmentState }
        }
    }
    # "Local/Cloud/Deploy Authority" and the WMI bridge entries exist on every Windows install.
    $builtin = '^(Local Authority|Cloud Authority|Deploy Authority|WMI_Bridge_Server|WMI_Bridge_SCCM_Server)$'
    $mdmReal = @($mdm | Where-Object { $_.Account -or ($_.Provider -notmatch $builtin) })
    $mdm = $mdmReal
    if ($mdmReal.Count -gt 0) {
        Add-Finding bad 'Ownership' ('Enrolled in device management (MDM): ' + (($mdmReal | ForEach-Object { (@($_.Provider, $_.Account) | Where-Object { $_ }) -join ' / ' }) -join '; ') + '. The organization can lock or wipe it remotely.')
    }
    $sccm = Q { Get-Service -Name CcmExec }
    if ($sccm) { Add-Finding warn 'Ownership' 'The Microsoft Configuration Manager (SCCM) client is installed. That is a corporate management agent; it usually means this was a company PC.' }

    # --- Autopilot (forces company sign-in after reset)
    $ap = Q { Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Provisioning\Diagnostics\Autopilot' }
    $apTenant = ''
    if ($ap) { $apTenant = [string]$ap.CloudAssignedTenantDomain }
    if ($apTenant) {
        Add-Finding bad 'Ownership' "Registered in Windows Autopilot for '$apTenant'. After a reset it will force a sign-in to that organization. Do not buy unless the organization removes it from Autopilot."
    }

    # --- Anti-theft agent (Absolute / Computrace)
    $abs = @(Q { Get-CimInstance Win32_Service | Where-Object { $_.Name -match '^rpcnet' -or $_.DisplayName -match 'Absolute|Computrace' -or $_.PathName -match 'rpcnet' } })
    if ($abs.Count -gt 0) {
        Add-Finding warn 'Ownership' ('Absolute/Computrace anti-theft agent found (' + (($abs | ForEach-Object { $_.DisplayName }) -join ', ') + '). The original owner may be able to track it or flag it as stolen. Ask for proof of ownership.')
    }

    if (-not $aad -and -not $dom -and $mdmReal.Count -eq 0 -and -not $apTenant -and -not $sccm) {
        Add-Finding good 'Ownership' 'Not joined to a company domain or Entra ID, not MDM-enrolled, and no Autopilot profile found.'
    }

    # --- BitLocker
    $blText = 'Unknown'
    $blOn = $false
    $ev = Q { Get-CimInstance -Namespace 'root\cimv2\Security\MicrosoftVolumeEncryption' -ClassName Win32_EncryptableVolume -Filter "DriveLetter='$($env:SystemDrive)'" }
    if ($ev) {
        $blMap = @{ 0 = 'Off'; 1 = 'On'; 2 = 'Unknown (locked?)' }
        $blText = $blMap[[int]$ev.ProtectionStatus]
        $blOn = ([int]$ev.ProtectionStatus -eq 1)
    } else {
        $v = Q { (New-Object -ComObject Shell.Application).NameSpace($env:SystemDrive).Self.ExtendedProperty('System.Volume.BitLockerProtection') }
        $shMap = @{ 0 = 'Not encryptable'; 1 = 'On'; 2 = 'Off'; 3 = 'Encrypting'; 4 = 'Decrypting'; 5 = 'Suspended'; 6 = 'On (locked)'; 8 = 'Waiting for activation' }
        if ($null -ne $v) { $blText = $shMap[[int]$v]; $blOn = (@(1, 3, 5, 6) -contains [int]$v) }
    }
    if ($blOn) {
        Add-Finding info 'Security' 'BitLocker / Device Encryption is on for the system drive. That is fine as long as the seller does "Reset this PC > Remove everything" before handing it over. Otherwise a firmware change can trigger a recovery-key prompt that only they can answer.'
    }

    # --- TPM / firmware / Secure Boot
    $tpmText = 'Not found'
    $tpm = Q { Get-CimInstance -Namespace 'root\cimv2\Security\MicrosoftTpm' -ClassName Win32_Tpm }
    if ($tpm) {
        $spec = ([string]$tpm.SpecVersion).Split(',')[0].Trim()
        $tpmText = "TPM $spec" + $(if ($tpm.IsEnabled_InitialValue) { ', enabled' } else { ', disabled' })
        $Ctx.Tpm2 = ($spec -like '2*')
    } else {
        $tpmDev = Q { @(Get-CimInstance Win32_PnPEntity -Filter "Name LIKE '%Trusted Platform Module%'")[0] }
        if ($tpmDev) { $tpmText = $tpmDev.Name; $Ctx.Tpm2 = ($tpmDev.Name -match '2\.0') }
        else { $Ctx.Tpm2 = $false }
    }
    $fwType = Q {
        Add-Type -Namespace LC -Name FW -MemberDefinition '[DllImport("kernel32.dll")] public static extern bool GetFirmwareType(ref uint t);' -ErrorAction SilentlyContinue
        $t = [uint32]0; [void][LC.FW]::GetFirmwareType([ref]$t); $t
    }
    $fwText = 'Unknown'
    if ($fwType -eq 1) { $fwText = 'Legacy BIOS'; $Ctx.Uefi = $false } elseif ($fwType -eq 2) { $fwText = 'UEFI'; $Ctx.Uefi = $true }
    $sb = Q { (Get-ItemProperty 'HKLM:\SYSTEM\CurrentControlSet\Control\SecureBoot\State').UEFISecureBootEnabled }
    $sbText = 'Unknown'
    if ($sb -eq 1) { $sbText = 'On'; $Ctx.SecureBoot = $true } elseif ($sb -eq 0) { $sbText = 'Off (supported)'; $Ctx.SecureBoot = $false } elseif ($Ctx.Uefi -eq $false) { $sbText = 'Not supported (legacy BIOS)' }

    if ($Ctx.IsWin10) {
        if ($Ctx.Tpm2 -and $Ctx.Uefi) { Add-Finding info 'Windows' 'For Windows 11: TPM 2.0 and UEFI are present. Also check that the CPU is on Microsoft''s supported list (roughly Intel 8th gen / AMD Ryzen 2000 or newer).' }
        else { Add-Finding warn 'Windows' 'For Windows 11: this laptop is missing TPM 2.0 and/or UEFI, so it probably cannot officially run Windows 11.' }
    }

    # --- Local accounts
    $users = @(Q { Get-LocalUser | Where-Object { $_.Enabled } } ) | ForEach-Object {
        $last = ''
        if ($_.LastLogon) { $last = $_.LastLogon.ToString('yyyy-MM-dd') }
        [pscustomobject]@{ 'Account' = $_.Name; 'Type' = $_.PrincipalSource; 'Last logon' = $last }
    }

    $t = [ordered]@{
        'Microsoft Entra ID (Azure AD) joined' = $(if ($aad) { Badge bad ("Yes - $tenant") } else { 'No' })
        'Domain joined'          = $(if ($dom) { Badge bad ("Yes - $($cs.Domain)") } else { 'No' })
        'Work/school account added' = $(if ($wpj) { 'Yes' } else { 'No' })
        'MDM enrollment'         = $(if ($mdmReal.Count) { Badge bad ('Yes (' + $mdmReal.Count + ')') } else { 'None found' })
        'Autopilot profile'      = $(if ($apTenant) { Badge bad $apTenant } else { 'None found' })
        'Anti-theft agent'       = $(if ($abs.Count) { Badge warn 'Absolute / Computrace' } else { 'None found' })
        'BitLocker (system drive)' = $blText
        'TPM'                    = $tpmText
        'Firmware'               = $fwText
        'Secure Boot'            = $sbText
    }
    $html += KvTable $t
    if ($mdm.Count) { $html += '<h4>Enrollment entries</h4>' + (GridTable $mdm @('Provider', 'Account', 'Enrollment type', 'State')) }
    $html += '<h4>Enabled local accounts</h4>' + (GridTable $users @('Account', 'Type', 'Last logon'))
    $html += Note 'An Autopilot registration lives in Microsoft''s cloud, so "None found" here is not a guarantee. The real test is to have the seller run <b>Settings &gt; System &gt; Recovery &gt; Reset this PC &gt; Remove everything</b> while you watch. Setup should then come up asking for a region, <i>not</i> a company sign-in page. Also restart into the BIOS setup: if it asks for a password, walk away.'
    Add-Section 'security' 'Ownership, management and security' $html
}

Invoke-Check 'Devices and drivers' 'devices' {
    $html = ''
    $all = @(Get-CimInstance Win32_PnPEntity)
    $present = @($all | Where-Object { $_.Present -ne $false })

    $codeMap = @{
        1 = 'Not configured correctly'; 3 = 'Driver corrupted or low memory'; 10 = 'Device cannot start'; 12 = 'Not enough free resources'
        14 = 'Needs restart'; 18 = 'Reinstall drivers'; 19 = 'Registry problem'; 21 = 'Being removed'; 22 = 'Disabled'; 24 = 'Not present / not working'
        28 = 'Driver not installed'; 29 = 'Disabled by firmware'; 31 = 'Driver failed to load'; 32 = 'Driver service disabled'; 37 = 'Driver failed to initialize'
        39 = 'Driver corrupted or missing'; 43 = 'Device reported a problem (code 43)'; 48 = 'Driver blocked'; 52 = 'Driver signature problem'
    }
    # Ignore software-only devices (VPN adapters, virtual switches etc.): they say nothing about the hardware.
    $problems = @($present | Where-Object {
            $_.ConfigManagerErrorCode -and $_.ConfigManagerErrorCode -ne 0 -and $_.ConfigManagerErrorCode -ne 45 -and
            $_.DeviceID -notmatch '^(ROOT|SWD|SW)\\' -and
            $_.Name -notmatch 'Virtual|VPN|Miniport|Hyper-V|TAP-|Wintun|WireGuard|Loopback|Kernel Debug|Remote NDIS'
        })
    $probRows = foreach ($p in $problems) {
        $code = [int]$p.ConfigManagerErrorCode
        $desc = $codeMap[$code]; if (-not $desc) { $desc = "Error code $code" }
        $name = $p.Name; if (-not $name) { $name = $p.DeviceID }
        $lvl = 'warn'
        if (@(10, 43) -contains $code) { $lvl = 'bad' }
        [pscustomobject]@{ 'Device' = $name; 'Class' = $p.PNPClass; 'Problem' = (Badge $lvl $desc); '_code' = $code; '_name' = $name }
    }
    $probRows = @($probRows)
    foreach ($r in ($probRows | Select-Object -First 8)) {
        switch ($r._code) {
            22 { Add-Finding warn 'Devices' "'$($r._name)' is disabled in Device Manager. Ask why: disabling a device is an easy way to hide a broken camera, Wi-Fi card or touchscreen." }
            29 { Add-Finding warn 'Devices' "'$($r._name)' is disabled in the BIOS/firmware. Check whether that was intentional." }
            28 { Add-Finding warn 'Devices' "No driver installed for '$($r._name)'. Usually fixed with the manufacturer's driver package, but test that the device actually works." }
            { $_ -in 10, 43 } { Add-Finding bad 'Devices' "'$($r._name)' reports a fault ($($codeMap[[int]$r._code])). This can mean failing hardware." }
            default { Add-Finding warn 'Devices' "'$($r._name)': $($codeMap[[int]$r._code])" }
        }
    }
    if ($probRows.Count -gt 8) { Add-Finding warn 'Devices' "...and $($probRows.Count - 8) more devices with problems (see Devices section)." }
    if ($probRows.Count -eq 0) { Add-Finding good 'Devices' 'No devices with errors in Device Manager.' }

    # Hardware inventory
    $btAll = @($present | Where-Object { $_.PNPClass -eq 'Bluetooth' })
    $btMain = @($btAll | Where-Object { $_.Name -notmatch 'Enumerator|RFCOMM|LE Generic|Generic Attribute|Generic Access|Device Identification|Service|Protocol|Transport|AVRCP|Hands-Free|Audio Gateway|Personal Area|Device \(' })
    if ($btAll.Count -gt 0 -and $btMain.Count -eq 0) { $btMain = @($btAll[0]) }

    $cats = [ordered]@{
        'Camera'               = @($present | Where-Object { @('Camera', 'Image') -contains $_.PNPClass })
        'Speakers / headphones'= @($present | Where-Object { $_.PNPClass -eq 'AudioEndpoint' -and $_.Name -match 'Speaker|Headphone|Lautsprecher|Haut-parleur|Altavoces' })
        'Microphone'           = @($present | Where-Object { $_.PNPClass -eq 'AudioEndpoint' -and $_.Name -match 'Microphone|Mic|Mikrofon' })
        'Wi-Fi'                = @($present | Where-Object { $_.PNPClass -eq 'Net' -and $_.Name -match 'Wi-?Fi|Wireless|802\.11|WLAN' -and $_.Name -notmatch 'Virtual|Direct' })
        'Bluetooth'            = $btMain
        'Ethernet'             = @($present | Where-Object { $_.PNPClass -eq 'Net' -and $_.Name -match 'Ethernet|GbE|Gigabit|Family Controller|2\.5G' -and $_.Name -notmatch 'Virtual|Hyper-V|VPN|Bluetooth|TAP|Kernel Debug' })
        'Fingerprint / face (Windows Hello)' = @($present | Where-Object { $_.PNPClass -eq 'Biometric' })
        'Touchpad'             = @($present | Where-Object { $_.Name -match 'touch ?pad|trackpad|Synaptics|ELAN|ALPS|Precision' -and @('HIDClass', 'Mouse') -contains $_.PNPClass })
        'Touchscreen'          = @($present | Where-Object { $_.Name -match 'touch screen|touchscreen' })
        'SD card reader'       = @($present | Where-Object { $_.Name -match 'card reader|SD Host|SD/MMC|CardReader|SDXC' })
        'Keyboard'             = @($present | Where-Object { $_.PNPClass -eq 'Keyboard' })
    }
    $invRows = foreach ($k in $cats.Keys) {
        $list = @($cats[$k])
        $names = @($list | ForEach-Object { $_.Name } | Where-Object { $_ } | Select-Object -Unique)
        $shown = ($names | Select-Object -First 4) -join '; '
        if ($names.Count -gt 4) { $shown += " (+$($names.Count - 4) more)" }
        $found = Badge 'info' 'Not found'
        if ($list.Count) { $found = Badge 'good' 'Yes' }
        [pscustomobject]@{ 'Component' = $k; 'Detected' = $found; 'Devices' = $shown }
    }
    if ($Ctx.IsLaptop) {
        if (-not $cats['Camera'].Count) { Add-Finding warn 'Devices' 'No webcam detected. It may be disabled in the BIOS, disconnected or broken, or the model may not have one.' }
        if (-not $cats['Wi-Fi'].Count) { Add-Finding bad 'Devices' 'No Wi-Fi adapter detected. The card may be missing, disabled or dead.' }
        if (-not $cats['Speakers / headphones'].Count) { Add-Finding warn 'Devices' 'No speaker output detected.' }
        if (-not $cats['Microphone'].Count) { Add-Finding warn 'Devices' 'No microphone detected.' }
    }

    $html += '<h4>Problem devices</h4>' + (GridTable $probRows @('Device', 'Class', 'Problem') 'No devices with errors.')
    $html += '<h4>Detected components</h4>' + (GridTable $invRows @('Component', 'Detected', 'Devices'))
    $html += Note '"Not found" is only a problem if this model is supposed to have that part. Detection is by device name, so unusual hardware can be missed.'
    Add-Section 'devices' 'Devices and drivers' $html
}

Invoke-Check 'Display and graphics' 'display' {
    $html = ''
    $gpus = foreach ($g in @(Get-CimInstance Win32_VideoController)) {
        if ($g.Name -match 'Basic Display|Basic Render') { Add-Finding warn 'Graphics' 'The graphics driver is the generic "Microsoft Basic Display Adapter". Install the proper driver, then check that the screen and graphics work normally.' }
        $res = ''
        if ($g.CurrentHorizontalResolution) { $res = "$($g.CurrentHorizontalResolution) x $($g.CurrentVerticalResolution) @ $($g.CurrentRefreshRate) Hz" }
        $dd = ''
        if ($g.DriverDate) { $dd = $g.DriverDate.ToString('yyyy-MM-dd') }
        [pscustomobject]@{ 'Graphics' = $g.Name; 'Driver' = $g.DriverVersion; 'Driver date' = $dd; 'Current mode' = $res; 'Status' = $g.Status }
    }
    $ids = @(Q { Get-CimInstance -Namespace root\wmi -ClassName WmiMonitorID })
    $prm = @(Q { Get-CimInstance -Namespace root\wmi -ClassName WmiMonitorBasicDisplayParams })
    $mons = foreach ($m in $ids) {
        if (-not $m) { continue }
        $dec = { param($a) (@($a) | Where-Object { $_ -ne 0 } | ForEach-Object { [char]$_ }) -join '' }
        $p = $prm | Where-Object { $_.InstanceName -eq $m.InstanceName } | Select-Object -First 1
        $size = ''
        if ($p -and $p.MaxHorizontalImageSize) {
            $size = Fmt '{0:0.0}"' ([Math]::Sqrt([Math]::Pow($p.MaxHorizontalImageSize, 2) + [Math]::Pow($p.MaxVerticalImageSize, 2)) / 2.54)
        }
        [pscustomobject]@{
            'Panel maker' = (& $dec $m.ManufacturerName)
            'Name'        = (& $dec $m.UserFriendlyName)
            'Product code'= (& $dec $m.ProductCodeID)
            'Made'        = $m.YearOfManufacture
            'Diagonal'    = $size
        }
    }
    $html += GridTable $gpus @('Graphics', 'Driver', 'Driver date', 'Current mode', 'Status')
    $html += '<h4>Screens</h4>' + (GridTable $mons @('Panel maker', 'Name', 'Product code', 'Made', 'Diagonal') 'Could not read monitor details.')
    $html += Note 'Laptop panels often show only a code here (e.g. AUO, BOE, LGD, SHP + a part number). A screen made long after the laptop suggests the panel was replaced. Use the <a href="#t-screen">screen test</a> below to look for dead pixels.'
    Add-Section 'display' 'Display and graphics' $html
}

Invoke-Check 'Network' 'network' {
    $html = ''
    $ad = @(Q { Get-NetAdapter -Physical }) | Where-Object { $_ } | ForEach-Object {
        [pscustomobject]@{ 'Adapter' = $_.Name; 'Hardware' = $_.InterfaceDescription; 'Status' = $_.Status; 'Link speed' = $_.LinkSpeed; 'MAC' = $_.MacAddress }
    }
    $prof = @(Q { Get-NetConnectionProfile })
    $internet = @($prof | Where-Object { $_.IPv4Connectivity -eq 'Internet' -or $_.IPv6Connectivity -eq 'Internet' })
    if ($internet.Count) { Add-Finding good 'Network' ('Connected to the internet via ' + (($internet | ForEach-Object { $_.InterfaceAlias }) -join ', ') + '.') }
    else { Add-Finding info 'Network' 'No internet connection right now. Connect to Wi-Fi (e.g. your phone hotspot) to prove the Wi-Fi works.' }

    $wl = [ordered]@{}
    $out = Q { & netsh.exe wlan show interfaces 2>$null }
    foreach ($line in @($out)) {
        if ([string]$line -match '^\s*(SSID|Signal|Radio type|Band|Channel|Receive rate \(Mbps\)|Transmit rate \(Mbps\)|State)\s+:\s(.+)$') {
            if (-not $wl.Contains($matches[1])) { $wl[$matches[1]] = $matches[2].Trim() }
        }
    }
    $html += GridTable $ad @('Adapter', 'Hardware', 'Status', 'Link speed', 'MAC')
    if ($wl.Count) { $html += '<h4>Wi-Fi link</h4>' + (KvTable $wl) }
    $html += Note 'For a quick real-world check, run a speed test in the browser, and pair your phone over Bluetooth.'
    Add-Section 'network' 'Network' $html
}

Invoke-Check 'Crash and hardware-error history' 'stability' {
    $html = ''
    $since = (Get-Date).AddDays(-365)
    $oldest = Q { (Get-WinEvent -LogName System -MaxEvents 1 -Oldest).TimeCreated }
    $defs = @(
        @{ Cat = 'Blue screen crash (BSOD)';         P = 'Microsoft-Windows-WER-SystemErrorReporting'; Id = @(1001) },
        @{ Cat = 'Blue screen crash (BSOD)';         P = 'BugCheck'; Id = @(1001) },
        @{ Cat = 'Unexpected shutdown / power loss'; P = 'Microsoft-Windows-Kernel-Power'; Id = @(41) },
        @{ Cat = 'Hardware error (WHEA)';            P = 'Microsoft-Windows-WHEA-Logger'; Level = @(1, 2) },
        @{ Cat = 'Corrected hardware error (WHEA)';  P = 'Microsoft-Windows-WHEA-Logger'; Level = @(3) },
        @{ Cat = 'Disk error / bad block';           P = 'disk'; Id = @(7, 11, 51, 153) },
        @{ Cat = 'File system corruption';           P = 'Microsoft-Windows-Ntfs'; Id = @(55) },
        @{ Cat = 'Storage controller reset';         P = 'stornvme'; Id = @(129) },
        @{ Cat = 'Storage controller reset';         P = 'storahci'; Id = @(129) }
    )
    $events = New-Object System.Collections.Generic.List[object]
    $seen = @{}
    foreach ($d in $defs) {
        $f = @{ LogName = 'System'; ProviderName = $d.P; StartTime = $since }
        if ($d.Id) { $f.Id = $d.Id }
        if ($d.Level) { $f.Level = $d.Level }
        # Unknown provider names throw rather than returning nothing, so isolate each query.
        $found = @(Q { Get-WinEvent -FilterHashtable $f -MaxEvents 300 -ErrorAction SilentlyContinue })
        foreach ($e in $found) {
            if (-not $e -or $seen.ContainsKey($e.RecordId)) { continue }
            $seen[$e.RecordId] = $true
            $events.Add([pscustomobject]@{ Cat = $d.Cat; Time = $e.TimeCreated; Provider = $e.ProviderName; Id = $e.Id; Msg = $e.Message })
        }
    }
    $count = @{}
    foreach ($e in $events) { $count[$e.Cat] = 1 + [int]$count[$e.Cat] }
    $cats = @('Blue screen crash (BSOD)', 'Unexpected shutdown / power loss', 'Hardware error (WHEA)', 'Corrected hardware error (WHEA)', 'Disk error / bad block', 'File system corruption', 'Storage controller reset')
    $sumRows = foreach ($c in $cats) {
        $n = [int]$count[$c]
        $last = ($events | Where-Object { $_.Cat -eq $c } | Sort-Object Time -Descending | Select-Object -First 1)
        $lvl = 'good'
        if ($n -gt 0) { $lvl = 'warn' }
        if ($n -gt 0 -and $c -match 'BSOD|Hardware error \(|Disk|corruption') { $lvl = 'bad' }
        if ($c -match 'Corrected' -and $n -gt 0) { $lvl = 'info' }
        $lastText = ''
        if ($last) { $lastText = $last.Time.ToString('yyyy-MM-dd HH:mm') }
        [pscustomobject]@{ 'Event type' = $c; 'Count' = (Badge $lvl ([string]$n)); 'Most recent' = $lastText }
    }

    $bsod = [int]$count['Blue screen crash (BSOD)']
    $kp = [int]$count['Unexpected shutdown / power loss']
    $whea = [int]$count['Hardware error (WHEA)']
    $disk = [int]$count['Disk error / bad block'] + [int]$count['File system corruption']
    $ctrl = [int]$count['Storage controller reset']
    if ($bsod -ge 3) { Add-Finding bad 'Stability' "$bsod blue-screen crashes in the logs. Repeated crashes often point to RAM, SSD or motherboard trouble." }
    elseif ($bsod -gt 0) { Add-Finding warn 'Stability' "$bsod blue-screen crash(es) in the logs. One-offs can be driver bugs; ask the seller about them." }
    if ($kp -ge 5) { Add-Finding warn 'Stability' "$kp unexpected shutdowns. Possible causes: a battery that cuts out, overheating, crashes, or just forced power-offs." }
    elseif ($kp -gt 0) { Add-Finding info 'Stability' "$kp unexpected shutdown(s) logged. A few are normal (e.g. holding the power button); many would be a concern." }
    if ($whea -gt 0) { Add-Finding bad 'Stability' "$whea uncorrected hardware error(s) reported by the CPU, memory or PCIe bus (WHEA)." }
    if ($disk -gt 0) { Add-Finding bad 'Stability' "$disk disk or file-system error(s) logged. Suspect the drive." }
    if ($ctrl -ge 3) { Add-Finding warn 'Stability' "$ctrl storage controller timeouts/resets. That can be an early sign of a failing SSD." }
    if (($bsod + $kp + $whea + $disk) -eq 0) { Add-Finding good 'Stability' 'No crashes, unexpected shutdowns or hardware errors in the event logs.' }

    $rel = Q { Get-CimInstance Win32_ReliabilityStabilityMetrics | Sort-Object TimeGenerated -Descending | Select-Object -First 1 }
    $dumps = Q { @(Get-ChildItem (Join-Path $env:SystemRoot 'Minidump') -Filter *.dmp).Count }

    $t = [ordered]@{}
    if ($oldest) {
        $from = $oldest; if ($from -lt $since) { $from = $since }
        $t['Log period covered'] = Fmt '{0:yyyy-MM-dd} to today ({1} days)' $from, ([int]((Get-Date) - $from).TotalDays)
    }
    if ($rel) { $t['Windows reliability index'] = Fmt '{0:0.0} / 10' $rel.SystemStabilityIndex }
    if ($null -ne $dumps) { $t['Crash dump files'] = $dumps }
    if ($rel -and $rel.SystemStabilityIndex -lt 5) { Add-Finding warn 'Stability' (Fmt 'Windows reliability index is low ({0:0.0}/10). Open Reliability Monitor (perfmon /rel) to see what has been failing.' $rel.SystemStabilityIndex) }

    $recent = $events | Where-Object { $_.Cat -notmatch 'Corrected' } | Sort-Object Time -Descending | Select-Object -First 15 | ForEach-Object {
        $first = ''
        if ($_.Msg) { $first = (([string]$_.Msg) -split "`r?`n")[0]; if ($first.Length -gt 180) { $first = $first.Substring(0, 180) + '...' } }
        [pscustomobject]@{ 'When' = $_.Time.ToString('yyyy-MM-dd HH:mm'); 'Type' = $_.Cat; 'Source' = "$($_.Provider) ($($_.Id))"; 'Detail' = $first }
    }

    if ($t.Count) { $html += KvTable $t }
    $html += GridTable $sumRows @('Event type', 'Count', 'Most recent')
    $html += '<h4>Most recent events</h4>' + (GridTable $recent @('When', 'Type', 'Source', 'Detail') 'Nothing to show.')
    $html += Note 'Logs only go back as far as Windows has been installed and the log size allows. A freshly reset laptop will look clean even if it has had problems.'
    Add-Section 'stability' 'Crash and hardware-error history' $html
}

if (-not $SkipStress) {
    Invoke-Check "CPU load test ($StressSeconds s)" 'stress' {
        $html = ''
        $sample = {
            $p = Get-CimInstance Win32_PerfFormattedData_Counters_ProcessorInformation -Filter "Name='_Total'"
            $mhz = [double]$p.ProcessorFrequency * [double]$p.PercentProcessorPerformance / 100
            # "Utility" can exceed 100 % when cores boost above base clock; cap it for display.
            [pscustomobject]@{ T = Get-Date; Util = [Math]::Min(100, [double]$p.PercentProcessorUtility); MHz = $mhz; Base = [double]$p.ProcessorFrequency }
        }
        $tempQ = {
            $z = @(Get-CimInstance -Namespace root\wmi -ClassName MSAcpi_ThermalZoneTemperature)
            ($z | ForEach-Object { $_.CurrentTemperature / 10 - 273.15 } | Measure-Object -Maximum).Maximum
        }
        if ($Ctx.OnBattery) { Write-Host '    Running on battery - plug the charger in for a meaningful result.' -ForegroundColor Yellow }
        Write-Host '    Measuring idle...'
        $idle = @(); for ($i = 0; $i -lt 3; $i++) { $s = Q $sample; if ($s) { $idle += $s }; Start-Sleep -Milliseconds 700 }
        $t0 = Q $tempQ

        $n = [Environment]::ProcessorCount
        $work = {
            param($seconds)
            $end = [DateTime]::UtcNow.AddSeconds($seconds)
            $x = 0.0
            while ([DateTime]::UtcNow -lt $end) { for ($i = 1; $i -lt 50000; $i++) { $x += [Math]::Sqrt($i) * [Math]::Sin($i) } }
            $x
        }
        $pool = [RunspaceFactory]::CreateRunspacePool(1, $n)
        $pool.Open()
        $jobs = for ($k = 0; $k -lt $n; $k++) {
            $p = [PowerShell]::Create(); $p.RunspacePool = $pool
            [void]$p.AddScript($work).AddArgument($StressSeconds)
            [pscustomobject]@{ P = $p; H = $p.BeginInvoke() }
        }
        Write-Host "    Loading all $n threads for $StressSeconds s. Listen: the fan should spin up, without grinding or rattling." -ForegroundColor White
        $load = @(); $temps = @()
        $end = (Get-Date).AddSeconds($StressSeconds - 1.5)   # stop sampling before the workers wind down
        while ((Get-Date) -lt $end) {
            Start-Sleep -Milliseconds 1500
            $s = Q $sample
            if ($s) {
                $load += $s
                $tc = Q $tempQ; if ($tc) { $temps += $tc }
                $tt = ''; if ($tc) { $tt = Fmt '  temp {0:0} C' $tc }
                Write-Host (Fmt '      {0,3:0} % busy  {1,5:0} MHz{2}' $s.Util, $s.MHz, $tt)
            }
        }
        foreach ($j in $jobs) { try { [void]$j.P.EndInvoke($j.H) } catch {}; $j.P.Dispose() }
        $pool.Close(); $pool.Dispose()

        if ($load.Count -lt 3) {
            Add-Section 'stress' 'CPU load test' '<p class="muted">Could not read processor performance counters on this PC.</p>'
            return
        }
        $base = ($load | Measure-Object Base -Maximum).Maximum
        $avgUtil = ($load | Measure-Object Util -Average).Average
        $third = [Math]::Max(1, [int][Math]::Floor($load.Count / 3))
        $firstAvg = ($load | Select-Object -First $third | Measure-Object MHz -Average).Average
        $lastAvg = ($load | Select-Object -Last $third | Measure-Object MHz -Average).Average
        $avg = ($load | Measure-Object MHz -Average).Average
        $min = ($load | Measure-Object MHz -Minimum).Minimum
        $idleMHz = 0; if ($idle.Count) { $idleMHz = ($idle | Measure-Object MHz -Average).Average }
        $maxTemp = $null; if ($temps.Count) { $maxTemp = ($temps | Measure-Object -Maximum).Maximum }

        $soft = 'warn'
        $batteryNote = ''
        if ($Ctx.OnBattery) { $soft = 'info'; $batteryNote = ' (ran on battery, which often limits speed on purpose; re-test plugged in)' }
        if ($avgUtil -lt 80) {
            Add-Finding info 'CPU load test' (Fmt 'The load test only reached {0:0} % CPU use on average, so the result is less meaningful (something else may be limiting it).' $avgUtil)
        }
        if ($lastAvg -lt 0.6 * $base) {
            Add-Finding $soft 'CPU load test' ((Fmt 'Under sustained load the CPU ran at only ~{0:0} MHz ({1:0} % of its {2:0} MHz base speed)' $lastAvg, (100 * $lastAvg / $base), $base) + $batteryNote + '. Likely causes: overheating (dust, dried thermal paste, weak fan), a power-saving mode, or a low-wattage charger.')
        } elseif ($lastAvg -lt 0.8 * $firstAvg) {
            Add-Finding $soft 'CPU load test' ((Fmt 'CPU speed fell from ~{0:0} MHz to ~{1:0} MHz during the test' $firstAvg, $lastAvg) + $batteryNote + '. It is heating up and throttling. Some drop is normal on thin laptops; a big drop suggests cooling problems.')
        } else {
            Add-Finding good 'CPU load test' (Fmt 'CPU held ~{0:0} MHz under full load ({1:0} % of base speed) without significant throttling.' $lastAvg, (100 * $lastAvg / $base))
        }
        if ($maxTemp -and $maxTemp -ge 95) { Add-Finding warn 'CPU load test' (Fmt 'Thermal sensor hit {0:0} C during the test.' $maxTemp) }

        $t = [ordered]@{
            'Threads loaded'          = $n
            'Power source'            = $(if ($Ctx.OnBattery) { 'Battery' } else { 'Charger' })
            'Average CPU use'         = Fmt '{0:0} %' $avgUtil
            'Base speed'              = Fmt '{0:0} MHz' $base
            'Idle speed'              = Fmt '{0:0} MHz' $idleMHz
            'Load: first third avg'   = Fmt '{0:0} MHz' $firstAvg
            'Load: last third avg'    = Fmt '{0:0} MHz' $lastAvg
            'Load: lowest sample'     = Fmt '{0:0} MHz' $min
        }
        if ($null -ne $t0 -or $maxTemp) {
            $t['ACPI thermal zone'] = (Fmt '{0:0} C idle, {1:0} C peak' $t0, $maxTemp) + ' (this sensor is often inaccurate)'
        }
        $html += KvTable $t
        $html += '<h4>Effective CPU speed during the test (MHz)</h4>' + (Sparkline ($load | ForEach-Object { $_.MHz }) $base 'base')
        $html += Note 'For a longer or more thorough stress test with real temperature readings, run HWiNFO (sensors) alongside OCCT or Cinebench for 10+ minutes.'
        Add-Section 'stress' 'CPU load test' $html
    }
}

# ================================================================== REPORT

Write-Host '[*] Writing report...' -ForegroundColor Cyan

$order = @{ bad = 0; warn = 1; info = 2; good = 3 }
$sorted = @($Findings | Sort-Object @{ Expression = { $order[$_.Level] } }, Area)
$nBad = @($Findings | Where-Object { $_.Level -eq 'bad' }).Count
$nWarn = @($Findings | Where-Object { $_.Level -eq 'warn' }).Count

if ($nBad -gt 0) { $verdictCls = 'bad'; $verdict = "$nBad serious issue(s) found. Read the red items before you buy." }
elseif ($nWarn -gt 0) { $verdictCls = 'warn'; $verdict = "No serious problems, but $nWarn thing(s) to check or negotiate on." }
else { $verdictCls = 'good'; $verdict = 'No problems found by the automated checks. Finish the hands-on tests below.' }

$labels = @{ bad = 'Problem'; warn = 'Check'; info = 'Info'; good = 'OK' }
$fHtml = New-Object System.Text.StringBuilder
[void]$fHtml.Append('<ul class="findings">')
foreach ($f in $sorted) {
    [void]$fHtml.Append('<li class="' + $f.Level + '"><span class="b ' + $f.Level + '">' + $labels[$f.Level] + '</span><span class="area">' + (HtmlEncode $f.Area) + '</span><span class="ft">' + (HtmlEncode $f.Text) + '</span></li>')
}
[void]$fHtml.Append('</ul>')

$nav = ($Sections | ForEach-Object { '<a href="#' + $_.Id + '">' + (HtmlEncode $_.Title) + '</a>' }) -join ''
$nav += '<a href="#interactive">Hands-on tests</a><a href="#checklist">Checklist</a><a href="#tools">More tools</a>'
$body = ($Sections | ForEach-Object { '<section class="card" id="' + $_.Id + '"><h2>' + (HtmlEncode $_.Title) + '</h2>' + $_.Html + '</section>' }) -join "`n"

$titleModel = (@($Ctx.Manufacturer, $Ctx.Model) | Where-Object { $_ }) -join ' '
$adminNote = ''
if (-not $IsAdmin) { $adminNote = '<div class="banner warn">Ran without Administrator rights, so disk SMART counters, TPM and BitLocker details are limited. For full results, run <b>Run-LaptopCheck.bat</b> and accept the prompt.</div>' }
$elapsed = [int]((Get-Date) - $Started).TotalSeconds

$css = @'
:root{--bg:#f5f6f8;--card:#fff;--fg:#1b2130;--muted:#5f6b7c;--line:#e2e6ec;--accent:#2563c9;
--bad:#b42318;--bad-bg:#fdecea;--warn:#8a5300;--warn-bg:#fff3dc;--good:#17733a;--good-bg:#e5f4ea;--info:#1f57a5;--info-bg:#e6effb}
@media (prefers-color-scheme:dark){:root{--bg:#121519;--card:#1b1f26;--fg:#e5e8ec;--muted:#9aa4b2;--line:#2b313a;--accent:#7fb0ff;
--bad:#ff8f86;--bad-bg:#3b1d1b;--warn:#ffc46b;--warn-bg:#382a14;--good:#7fd99b;--good-bg:#16301f;--info:#8db8ff;--info-bg:#18283f}}
*{box-sizing:border-box}
body{margin:0;background:var(--bg);color:var(--fg);font:15px/1.55 "Segoe UI",system-ui,-apple-system,sans-serif}
main{max-width:1120px;margin:0 auto;padding:24px 16px 80px}
a{color:var(--accent)}
h1{font-size:26px;margin:0 0 4px}h2{font-size:19px;margin:0 0 12px}h3{font-size:16px;margin:18px 0 6px}h4{font-size:14px;margin:18px 0 6px;color:var(--muted);text-transform:uppercase;letter-spacing:.04em}
.sub{color:var(--muted);font-size:14px}
.card{background:var(--card);border:1px solid var(--line);border-radius:12px;padding:18px 20px;margin:16px 0}
.banner{border-radius:10px;padding:12px 16px;margin:14px 0;font-weight:600}
.banner.bad{background:var(--bad-bg);color:var(--bad)}.banner.warn{background:var(--warn-bg);color:var(--warn)}.banner.good{background:var(--good-bg);color:var(--good)}
nav{display:flex;flex-wrap:wrap;gap:6px;margin:12px 0}
nav a{font-size:13px;padding:4px 10px;border:1px solid var(--line);border-radius:999px;text-decoration:none;background:var(--card)}
.tw{overflow-x:auto}
table{border-collapse:collapse;width:100%;font-size:14px}
th,td{text-align:left;padding:7px 10px;border-bottom:1px solid var(--line);vertical-align:top}
table.grid th{font-size:12px;color:var(--muted);font-weight:600;white-space:nowrap}
table.kv th{width:250px;color:var(--muted);font-weight:500}
.b{display:inline-block;padding:1px 9px;border-radius:999px;font-size:12px;font-weight:600;white-space:nowrap}
.b.bad{background:var(--bad-bg);color:var(--bad)}.b.warn{background:var(--warn-bg);color:var(--warn)}.b.good{background:var(--good-bg);color:var(--good)}.b.info{background:var(--info-bg);color:var(--info)}
.findings{list-style:none;margin:0;padding:0}
.findings li{display:grid;grid-template-columns:78px 120px 1fr;gap:10px;padding:8px 0;border-bottom:1px solid var(--line);align-items:start}
.findings .area{color:var(--muted);font-size:13px;padding-top:1px}
@media (max-width:640px){.findings li{grid-template-columns:1fr}table.kv th{width:auto}}
.note{color:var(--muted);font-size:13px;margin:12px 0 0}
code{background:var(--bg);padding:1px 5px;border-radius:4px}
svg.spark{width:100%;height:160px;background:var(--bg);border-radius:8px}
svg.spark .line{fill:none;stroke:var(--accent);stroke-width:2.5;vector-effect:non-scaling-stroke}
svg.spark .ref{stroke:var(--muted);stroke-dasharray:6 5;stroke-width:1;vector-effect:non-scaling-stroke}
svg.spark .lbl{fill:var(--muted);font-size:12px}
button{font:inherit;font-size:14px;padding:7px 14px;border-radius:8px;border:1px solid var(--line);background:var(--bg);color:var(--fg);cursor:pointer;margin:4px 6px 4px 0}
button:hover{border-color:var(--accent)}button:disabled{opacity:.5;cursor:default}
.kb{margin:12px 0;user-select:none}
.kb-row{display:flex;gap:4px;margin-bottom:4px}
.key{min-width:0;height:40px;border:1px solid var(--line);border-radius:6px;display:flex;align-items:center;justify-content:center;font-size:12px;background:var(--bg);overflow:hidden;white-space:nowrap}
.key.hit{background:var(--good);color:var(--card);border-color:var(--good)}
.key.down{outline:3px solid var(--accent);outline-offset:-1px}
.key.na{opacity:.45;border-style:dashed}
.log{font:12px/1.5 Consolas,monospace;color:var(--muted);max-height:150px;overflow:auto;background:var(--bg);border-radius:8px;padding:8px;margin-top:8px}
#screenOv{position:fixed;inset:0;display:none;z-index:1000;cursor:none}
#ovHint{position:absolute;left:50%;top:20px;transform:translateX(-50%);background:rgba(0,0,0,.7);color:#fff;padding:8px 14px;border-radius:8px;font-size:14px;transition:opacity .6s;max-width:90%}
.av{display:flex;flex-wrap:wrap;gap:16px;align-items:flex-start}
video{width:360px;max-width:100%;background:#000;border-radius:8px;aspect-ratio:4/3}
.meter{width:260px;height:14px;background:var(--bg);border:1px solid var(--line);border-radius:7px;overflow:hidden}
.meter>div{height:100%;width:0;background:var(--good);transition:width .08s}
canvas#pad{width:100%;height:320px;border:1px dashed var(--muted);border-radius:10px;touch-action:none;background:var(--bg);display:block}
.chip{display:inline-block;padding:2px 10px;border-radius:999px;font-size:13px;border:1px solid var(--line);margin:4px 4px 0 0;color:var(--muted)}
.chip.ok{background:var(--good-bg);color:var(--good);border-color:transparent}
.checklist label{display:flex;gap:10px;padding:6px 0;border-bottom:1px solid var(--line);align-items:flex-start}
.checklist input{margin-top:4px;flex:none}
pre{white-space:pre-wrap;margin:0}
@media print{nav,.interactive,button{display:none!important}.card{break-inside:avoid}}
'@

$static = @'
<section class="card interactive" id="interactive">
<h2>Hands-on tests</h2>
<p class="sub">These run in this page. Do them with the seller present. Nothing is uploaded anywhere.</p>

<h3>1. Keyboard</h3>
<p>Click <b>Start</b>, then press every key once. Keys turn green as they register. Watch for keys that light up without being pressed or that auto-repeat on their own (a stuck key). <b>Fn</b> isn't visible to browsers, so test it with brightness/volume shortcuts. Don't press Ctrl+W (it closes the tab). On some laptops F1-F12 are media keys by default; those show under "other keys".</p>
<button id="kbStart">Start keyboard test</button><button id="kbReset">Reset</button> <b id="kbCount"></b> <span id="kbState" class="sub"></span>
<div class="kb" id="kb"></div>
<div class="sub">Other keys: <span id="kbOther">none yet</span></div>
<div class="log" id="kbLog"></div>

<h3 id="t-screen">2. Screen (dead pixels, bleed, uniformity)</h3>
<p>Shows full-screen solid colors. Click or press Space for the next color, Esc to exit. On <b>black</b> look for bright dots and light leaking from the edges (best in a dim room). On <b>white</b> look for dark dots, stains and pressure marks. Also gently flex the lid on white: flickering or lines mean a bad cable or panel.</p>
<button id="scrStart">Start screen test</button>
<div id="screenOv"><div id="ovHint"></div></div>

<h3>3. Speakers</h3>
<p>Set the volume to about 70 %. Check that the left and right tones come from the correct side. The sweep goes from deep bass to high treble: listen for rattling, buzzing or crackling.</p>
<button id="sndL">Left speaker</button><button id="sndR">Right speaker</button><button id="sndB">Both</button><button id="sndSweep">10 s frequency sweep</button>
<p class="sub">Plug earbuds into the headphone jack and repeat the left/right test.</p>

<h3>4. Webcam and microphone</h3>
<p>The browser will ask for permission. Speak and watch the level bar, then record a short clip and play it back to hear the quality.</p>
<button id="camStart">Start camera and mic</button><button id="camStop">Stop</button><button id="micRec" disabled>Record 5 s and play back</button>
<div class="av"><video id="cam" autoplay playsinline muted></video>
<div><div class="sub">Mic level</div><div class="meter"><div id="micBar"></div></div><audio id="micPlay" controls style="margin-top:10px;max-width:260px"></audio><pre class="sub" id="avDevs"></pre></div></div>
<p class="sub" id="avMsg"></p>

<h3>5. Touchpad / touchscreen / pen</h3>
<p>Slowly move a finger over the <b>whole</b> touchpad surface inside the box in a zig-zag. The thin line should be smooth, with no gaps or jumps (dead zones). Then click-drag, press the left and right click areas, and try two-finger scrolling and pinching. On a touchscreen, draw with several fingers at once.</p>
<div><span class="chip" data-pad="move">Pointer moves</span><span class="chip" data-pad="left">Left click</span><span class="chip" data-pad="right">Right click</span><span class="chip" data-pad="scroll">Two-finger scroll</span><span class="chip" data-pad="pinch">Pinch zoom</span><span class="chip" data-pad="touch">Touchscreen</span><span class="chip" data-pad="pen">Pen</span> <span class="sub">Max simultaneous touches: <b id="padTouch">0</b></span></div>
<p><button id="padClear">Clear</button></p>
<canvas id="pad"></canvas>
</section>

<section class="card" id="checklist">
<h2>Physical checklist</h2>
<div class="checklist">
<label><input type="checkbox"> Serial number on the bottom sticker matches the one at the top of this report.</label>
<label><input type="checkbox"> The charger is the original or correct wattage, and the plug doesn't wiggle or cut out in the port.</label>
<label><input type="checkbox"> Unplug the charger: the laptop stays on and the battery percentage drops slowly.</label>
<label><input type="checkbox"> No swollen battery: the case is flat, the touchpad isn't raised, the bottom panel doesn't bulge or rock on a table.</label>
<label><input type="checkbox"> Hinges open and close smoothly, with no cracking sounds, wobble or cracked plastic near the hinge.</label>
<label><input type="checkbox"> Case: no cracks, dents, missing screws, stripped screw heads or liquid stains (look under the keyboard edges too).</label>
<label><input type="checkbox"> Screen: no pressure marks, keyboard-imprint marks, deep scratches, or flicker when you move the lid.</label>
<label><input type="checkbox"> Every USB-A and USB-C port recognizes a USB stick or your phone; USB-C charging works on the ports meant for it.</label>
<label><input type="checkbox"> HDMI / display output works (if you can test it), and the headphone jack works.</label>
<label><input type="checkbox"> Wi-Fi connects (your phone hotspot works) and Bluetooth pairs with your phone.</label>
<label><input type="checkbox"> Keyboard backlight, fingerprint reader / Windows Hello face login, and the webcam privacy shutter work (if fitted).</label>
<label><input type="checkbox"> Restart and open the BIOS/UEFI setup (usually F2, F1, F10, Del or Esc at power-on). It must <b>not</b> ask for a password.</label>
<label><input type="checkbox"> Run the maker's built-in diagnostics: Dell F12 &gt; Diagnostics, HP Esc then F2, Lenovo F10 or Lenovo Diagnostics, ASUS MyASUS, Surface Diagnostic Toolkit.</label>
<label><input type="checkbox"> Fan spins up under the load test and isn't grinding; the bottom doesn't get painfully hot.</label>
<label><input type="checkbox"> Before paying: the seller runs Settings &gt; System &gt; Recovery &gt; Reset this PC &gt; <b>Remove everything</b>, and setup restarts with no company sign-in screen.</label>
<label><input type="checkbox"> The seller has removed the device from their Microsoft account (account.microsoft.com/devices) and signed out of everything.</label>
</div>
</section>

<section class="card" id="tools">
<h2>More free tools</h2>
<ul>
<li><b>Manufacturer pre-boot diagnostics</b> (built in, see checklist): the most thorough hardware test, needs nothing installed.</li>
<li><b>HWiNFO</b> (portable): real sensor readings (CPU temperature, fan speed, power draw), battery wear, SMART. Run "Sensors only" during a stress test.</li>
<li><b>CrystalDiskInfo</b> (portable): detailed SMART health for every drive. <b>CrystalDiskMark</b> for speed.</li>
<li><b>OCCT</b> or <b>Cinebench</b>: longer CPU/GPU stress tests (10+ minutes) to expose overheating.</li>
<li><b>Windows Memory Diagnostic</b> (<code>mdsched.exe</code>, built in) or <b>MemTest86</b> (bootable USB): RAM testing.</li>
<li><b>Reliability Monitor</b> (<code>perfmon /rel</code>, built in): a timeline of crashes and failures.</li>
<li><b>BatteryInfoView</b> (NirSoft): live battery wear and charge rate.</li>
</ul>
</section>
'@

$js = @'
<script>
(function(){
'use strict';
var $=function(id){return document.getElementById(id);};

/* ---------------- keyboard ---------------- */
var ovOpen=false;
try{
var row=function(s){return s.split('').map(function(c){return ['Key'+c,c];});};
var digits='1234567890'.split('').map(function(d){return ['Digit'+d,d];});
var fkeys=[];for(var i=1;i<=12;i++)fkeys.push(['F'+i,'F'+i]);
var LAYOUT=[
 [['Escape','Esc']].concat(fkeys,[['PrintScreen','PrtSc'],['Insert','Ins'],['Delete','Del']]),
 [['Backquote','`']].concat(digits,[['Minus','-'],['Equal','='],['Backspace','Backspace',2]]),
 [['Tab','Tab',1.5]].concat(row('QWERTYUIOP'),[['BracketLeft','['],['BracketRight',']'],['Backslash','\\',1.5]]),
 [['CapsLock','Caps',1.75]].concat(row('ASDFGHJKL'),[['Semicolon',';'],['Quote',"'"],['Enter','Enter',2.25]]),
 [['ShiftLeft','Shift',2.25]].concat(row('ZXCVBNM'),[['Comma',','],['Period','.'],['Slash','/'],['ShiftRight','Shift',2.75]]),
 [['ControlLeft','Ctrl',1.25],['Fn','Fn',1,1],['MetaLeft','Win',1.25],['AltLeft','Alt',1.25],['Space','Space',5],['AltRight','Alt',1.25],['ContextMenu','Menu'],['ControlRight','Ctrl',1.25],['ArrowLeft',String.fromCharCode(8592)],['ArrowUp',String.fromCharCode(8593)],['ArrowDown',String.fromCharCode(8595)],['ArrowRight',String.fromCharCode(8594)]]
];
var kb=$('kb'),keyEls={},total=0;
LAYOUT.forEach(function(r){var d=document.createElement('div');d.className='kb-row';r.forEach(function(k){var e=document.createElement('div');e.className='key'+(k[3]?' na':'');e.textContent=k[1];var w=k[2]||1;e.style.flex=w+' '+w+' 0';if(k[3]){e.title='Not detectable in a browser';}else{keyEls[k[0]]=e;total++;}d.appendChild(e);});kb.appendChild(d);});
var hit={},nHit=0,other={},kbOn=false;
function upd(){var o=Object.keys(other);$('kbCount').textContent=nHit+' / '+total+' keys';$('kbOther').textContent=o.length?o.join(', '):'none yet';}
function log(t){var l=$('kbLog'),s=document.createElement('div');s.textContent=t;l.insertBefore(s,l.firstChild);while(l.childNodes.length>40)l.removeChild(l.lastChild);}
function onKey(e){
  if(!kbOn||ovOpen)return;
  e.preventDefault();e.stopPropagation();
  var code=e.code||('key:'+e.key),el=keyEls[code];
  if(e.type==='keydown'){
    if(el){if(!hit[code]){hit[code]=1;nHit++;}el.classList.add('hit','down');}else{other[code]=1;}
    log('down '+code+(e.key&&e.key.length===1?'  "'+e.key+'"':'')+(e.repeat?'   [auto-repeat]':''));
  }else{
    if(el)el.classList.remove('down');
    if(code==='PrintScreen'&&el&&!hit[code]){hit[code]=1;nHit++;el.classList.add('hit');log('up PrintScreen (only sends key-up)');}
  }
  upd();
}
document.addEventListener('keydown',onKey,true);document.addEventListener('keyup',onKey,true);
window.addEventListener('blur',function(){Object.keys(keyEls).forEach(function(k){keyEls[k].classList.remove('down');});});
$('kbStart').onclick=function(){kbOn=!kbOn;this.textContent=kbOn?'Stop keyboard test':'Start keyboard test';this.blur();$('kbState').textContent=kbOn?'Listening: press every key (click Stop when done)':'';};
$('kbReset').onclick=function(){hit={};nHit=0;other={};Object.keys(keyEls).forEach(function(k){keyEls[k].classList.remove('hit','down');});$('kbLog').textContent='';upd();};
upd();
}catch(err){console.error(err);}

/* ---------------- screen ---------------- */
try{
var ov=$('screenOv'),hint=$('ovHint'),ci=0,hintT=0;
var COLORS=['#000000','#ffffff','#ff0000','#00ff00','#0000ff','#808080','linear-gradient(90deg,#000,#fff)'];
var NAMES=['Black: look for bright stuck pixels and light bleeding from the edges','White: look for dark dead pixels, dust under the screen, stains','Red: look for pixels that are a different color','Green: look for pixels that are a different color','Blue: look for pixels that are a different color','Gray: look for uneven brightness, tint or blotches','Gradient: look for banding or color steps'];
function paint(){ov.style.background=COLORS[ci];hint.textContent=(ci+1)+'/'+COLORS.length+'  '+NAMES[ci]+'.  Click or Space = next, Esc = exit';hint.style.opacity=1;clearTimeout(hintT);hintT=setTimeout(function(){hint.style.opacity=0;},3000);}
function openOv(){ci=0;ovOpen=true;ov.style.display='block';paint();if(ov.requestFullscreen){ov.requestFullscreen().catch(function(){});}}
function closeOv(){ovOpen=false;ov.style.display='none';if(document.fullscreenElement&&document.exitFullscreen){document.exitFullscreen().catch(function(){});}}
function step(d){ci+=d;if(ci<0)ci=0;if(ci>=COLORS.length){closeOv();return;}paint();}
ov.addEventListener('click',function(){step(1);});
ov.addEventListener('contextmenu',function(e){e.preventDefault();step(-1);});
document.addEventListener('keydown',function(e){if(!ovOpen)return;e.preventDefault();if(e.key==='Escape')closeOv();else if(e.key==='ArrowLeft'||e.key==='Backspace')step(-1);else step(1);});
document.addEventListener('fullscreenchange',function(){if(!document.fullscreenElement&&ovOpen)closeOv();});
$('scrStart').onclick=openOv;
}catch(err){console.error(err);}

/* ---------------- audio ---------------- */
var ac=null;
function A(){if(!ac)ac=new(window.AudioContext||window.webkitAudioContext)();if(ac.state==='suspended')ac.resume();return ac;}
try{
function tone(pan,f,dur){var a=A(),t=a.currentTime,o=a.createOscillator(),g=a.createGain(),p=a.createStereoPanner();o.frequency.value=f;p.pan.value=pan;
 g.gain.setValueAtTime(0.0001,t);g.gain.exponentialRampToValueAtTime(0.35,t+0.05);g.gain.setValueAtTime(0.35,t+dur-0.15);g.gain.exponentialRampToValueAtTime(0.0001,t+dur);
 o.connect(g);g.connect(p);p.connect(a.destination);o.start(t);o.stop(t+dur+0.05);}
function sweep(){var a=A(),t=a.currentTime,o=a.createOscillator(),g=a.createGain();o.frequency.setValueAtTime(40,t);o.frequency.exponentialRampToValueAtTime(15000,t+10);
 g.gain.setValueAtTime(0.0001,t);g.gain.exponentialRampToValueAtTime(0.25,t+0.3);g.gain.setValueAtTime(0.25,t+9.7);g.gain.exponentialRampToValueAtTime(0.0001,t+10);
 o.connect(g);g.connect(a.destination);o.start(t);o.stop(t+10.1);}
$('sndL').onclick=function(){tone(-1,440,1.3);};$('sndR').onclick=function(){tone(1,440,1.3);};$('sndB').onclick=function(){tone(0,440,1.3);};$('sndSweep').onclick=sweep;
}catch(err){console.error(err);}

/* ---------------- camera / mic ---------------- */
try{
var camStream=null,micStream=null,raf=0;
function meter(s){var a=A(),src=a.createMediaStreamSource(s),an=a.createAnalyser();an.fftSize=1024;src.connect(an);var buf=new Uint8Array(an.fftSize),bar=$('micBar');
 (function loop(){an.getByteTimeDomainData(buf);var sum=0;for(var i=0;i<buf.length;i++){var x=(buf[i]-128)/128;sum+=x*x;}var rms=Math.sqrt(sum/buf.length);bar.style.width=Math.min(100,rms*350)+'%';raf=requestAnimationFrame(loop);})();}
$('camStart').onclick=function(){
 var msg=$('avMsg');msg.textContent='';
 if(!navigator.mediaDevices||!navigator.mediaDevices.getUserMedia){msg.textContent='This browser blocks camera/mic on local files. Use the Windows Camera and Sound Recorder apps instead.';return;}
 navigator.mediaDevices.getUserMedia({video:true}).then(function(s){camStream=s;$('cam').srcObject=s;}).catch(function(e){msg.textContent+='Camera: '+e.name+' ('+e.message+'). ';})
 .then(function(){return navigator.mediaDevices.getUserMedia({audio:true}).then(function(s){micStream=s;meter(s);$('micRec').disabled=false;}).catch(function(e){msg.textContent+='Microphone: '+e.name+' ('+e.message+'). ';});})
 .then(function(){return navigator.mediaDevices.enumerateDevices();}).then(function(devs){$('avDevs').textContent=devs.filter(function(d){return d.kind!=='audiooutput';}).map(function(d){return (d.kind==='videoinput'?'Camera: ':'Mic: ')+(d.label||'(unnamed)');}).join('\n');
   if(msg.textContent)msg.textContent+=' If access is blocked or "NotFoundError", try the Windows Camera / Sound Recorder apps; NotReadableError usually means another app is using the device, or it is faulty.';}).catch(function(){});
};
$('micRec').onclick=function(){if(!micStream||!window.MediaRecorder)return;var btn=this,rec=new MediaRecorder(micStream),chunks=[];
 rec.ondataavailable=function(e){chunks.push(e.data);};
 rec.onstop=function(){var au=$('micPlay');au.src=URL.createObjectURL(new Blob(chunks,{type:rec.mimeType}));au.play();btn.disabled=false;btn.textContent='Record 5 s and play back';};
 rec.start();btn.disabled=true;btn.textContent='Recording... speak now';setTimeout(function(){rec.stop();},5000);};
$('camStop').onclick=function(){[camStream,micStream].forEach(function(s){if(s)s.getTracks().forEach(function(t){t.stop();});});cancelAnimationFrame(raf);$('cam').srcObject=null;$('micBar').style.width='0';$('micRec').disabled=true;};
}catch(err){console.error(err);}

/* ---------------- touchpad ---------------- */
try{
var pad=$('pad'),pc=pad.getContext('2d'),active={},hover=null,maxT=0,dpr=1;
function size(){var r=pad.getBoundingClientRect();dpr=window.devicePixelRatio||1;pad.width=Math.round(r.width*dpr);pad.height=Math.round(r.height*dpr);pc.setTransform(dpr,0,0,dpr,0,0);pc.lineCap='round';pc.lineJoin='round';}
size();window.addEventListener('resize',size);
function flag(k){var el=document.querySelector('[data-pad="'+k+'"]');if(el)el.classList.add('ok');}
function pos(e){var r=pad.getBoundingClientRect();return {x:e.clientX-r.left,y:e.clientY-r.top};}
function line(a,b,color,w){pc.strokeStyle=color;pc.lineWidth=w;pc.beginPath();pc.moveTo(a.x,a.y);pc.lineTo(b.x,b.y);pc.stroke();}
pad.addEventListener('pointerdown',function(e){try{pad.setPointerCapture(e.pointerId);}catch(x){}active[e.pointerId]=pos(e);
 if(e.pointerType==='mouse'){flag(e.button===2?'right':(e.button===1?'middle':'left'));}else{flag(e.pointerType);}
 if(e.pointerType==='touch'){var n=Object.keys(active).length;if(n>maxT){maxT=n;$('padTouch').textContent=maxT;}}});
pad.addEventListener('pointermove',function(e){var p=pos(e),a=active[e.pointerId];
 if(a){var c=e.pointerType==='touch'?'#e8710a':(e.pointerType==='pen'?'#9334e6':'#2563c9');line(a,p,c,e.pointerType==='pen'?Math.max(1,(e.pressure||0.5)*7):3);active[e.pointerId]=p;}
 else if(e.pointerType==='mouse'){flag('move');if(hover)line(hover,p,'rgba(128,128,128,.8)',1);hover=p;}});
['pointerup','pointercancel'].forEach(function(t){pad.addEventListener(t,function(e){delete active[e.pointerId];});});
pad.addEventListener('pointerleave',function(){hover=null;});
pad.addEventListener('contextmenu',function(e){e.preventDefault();});
pad.addEventListener('wheel',function(e){e.preventDefault();flag(e.ctrlKey?'pinch':'scroll');},{passive:false});
$('padClear').onclick=function(){pc.clearRect(0,0,pad.width,pad.height);};
}catch(err){console.error(err);}
})();
</script>
'@

$html = @"
<!doctype html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Laptop Check - $(HtmlEncode $titleModel)</title>
<style>$css</style></head>
<body><main>
<header>
<h1>Laptop Check: $(HtmlEncode $titleModel)</h1>
<div class="sub">Serial <b>$(HtmlEncode $Ctx.Serial)</b> &middot; checked $(HtmlEncode ($Started.ToString('yyyy-MM-dd HH:mm'))) &middot; took $elapsed s &middot; administrator: $(if ($IsAdmin) { 'yes' } else { 'no' })</div>
</header>
$adminNote
<div class="banner $verdictCls">$(HtmlEncode $verdict)</div>
<nav>$nav</nav>
<section class="card" id="summary"><h2>Findings</h2>$($fHtml.ToString())
<p class="note">The automated checks can't see cosmetic damage, a BIOS password, dead pixels or broken keys. Do the hands-on tests and the checklist below too.</p></section>
$body
$static
</main>
$js
</body></html>
"@

$safe = ((@($Ctx.Manufacturer, $Ctx.Serial) | Where-Object { $_ }) -join '_') -replace '[^A-Za-z0-9_-]', ''
if (-not $safe) { $safe = 'laptop' }
$reportPath = Join-Path $OutputDir ("LaptopCheck_{0}_{1}.html" -f $safe, $Stamp)
[System.IO.File]::WriteAllText($reportPath, $html, (New-Object System.Text.UTF8Encoding($false)))

# ------------------------------------------------------------------ console summary
Write-Host ''
$colors = @{ bad = 'Red'; warn = 'Yellow'; info = 'Gray'; good = 'Green' }
foreach ($f in $sorted) {
    Write-Host ('  [{0,-7}] ' -f $labels[$f.Level]) -ForegroundColor $colors[$f.Level] -NoNewline
    Write-Host ($f.Area + ': ' + $f.Text)
}
Write-Host ''
Write-Host ('  ' + $verdict) -ForegroundColor $colors[$verdictCls]
Write-Host "  Report: $reportPath" -ForegroundColor White
Write-Host ''
if (-not $NoOpen) { Start-Process $reportPath }
