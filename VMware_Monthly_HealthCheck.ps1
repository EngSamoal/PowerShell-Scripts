#Requires -Version 5.1
<#
.SYNOPSIS
    VMware Monthly Health Check - Read-only automated collection and HTML dashboard generation
    for a chosen reporting interval (e.g. 1-September-2026 to 30-September-2026).

.DESCRIPTION
    Replaces the manual monthly vCenter/ESXi health-check reports with a single read-only
    PowerCLI collection run from an already-authenticated laptop session.

    - Uses whatever vCenter sessions are already connected (Connect-VIServer done beforehand).
    - Auto-discovers clusters, hosts, datastores, vSAN, vDS/port groups and VMs per vCenter -
      nothing about the infrastructure is hard-coded.
    - Produces ONE combined HTML dashboard covering every connected vCenter ("site"), with an
      Overview page (most important points across all sites) and one full-detail page per site
      covering:
        - Executive summary (risk counts, DRS/HA)
        - Environment overview (versions, hosts, clusters, storage type)
        - Networking health (vDS/VLANs, NIC teaming, MTU consistency, NIC redundancy)
        - Performance & capacity (CPU/Memory/Storage utilization)
        - Storage / datastores (full per-datastore table)
        - VM inventory / guest OS distribution
        - Security & compliance (Secure Boot, local accounts, syslog)
        - Backup & disaster recovery
        - Action plan (itemized Warning/Critical findings)
        - Per-cluster breakdown
      Appliance health and host hardware-sensor checks are intentionally NOT collected or
      reported - out of scope for this dashboard.
    - When a vCenter has more than one cluster, per-cluster data (hosts, capacity, VM counts)
      is aggregated up to the site level for the dashboard, with its own per-cluster table too.
    - A failure collecting one item is logged and skipped; the script always continues.
    - NEVER writes/modifies anything in vCenter. Every cmdlet used below is read-only
      (Get-*, no Set-*/New-*/Remove-*, no config changes, no SSH enablement).

.NOTES
    Every threshold below (capacity %, license expiry windows) is a CONFIGURABLE PARAMETER, not
    an assumed company standard - raw values/status are always shown alongside any computed flag.

    Backup & Disaster Recovery status comes from the backup product's own console (e.g. Cohesity,
    Veeam), not vCenter - supply/override it via -BackupInfo (defaults are pre-filled for the
    current real sites). If a site isn't in -BackupInfo at all, that panel is rendered as
    "Manual/External Required" rather than fabricated.

    -SiteMapPath (default C:\temp\VMware_Weekly_Health_Check_SiteMap.xml) is loaded automatically if the file exists, so you
    don't have to retype -SiteMap on every run. Expected shape - one <Site> element per vCenter:
        <SiteMap>
          <Site vCenter="tb-dhci-vc01.seventb.local" Name="Tabuk" />
          <Site vCenter="sf-vc.sixflags.local" Name="SF" />
          <Site vCenter="amc-vc.amc.local" Name="SceneCinema" />
        </SiteMap>
    "vCenter" must match the server name exactly as it appears when connected (the same string
    shown in "Connected vCenter sessions: ..." when the script starts). Missing/unreadable file is
    not an error - the script just falls back to -SiteMap / the automatic name detection below.

.EXAMPLE
    # Reporting interval passed on the command line:
    .\VMware_Monthly_HealthCheck.ps1 -StartDate '1-September-2026' -EndDate '30-September-2026'

.EXAMPLE
    # No dates passed - the script prompts for Start/End date (press Enter for the previous full month).
    .\VMware_Monthly_HealthCheck.ps1

.EXAMPLE
    # Already connected: Connect-VIServer tb-vc.aq.local - overrides the built-in -BackupInfo
    # default for this one site, e.g. once its Cohesity job history for the month is checked.
    .\VMware_Monthly_HealthCheck.ps1 -StartDate '1-September-2026' -EndDate '30-September-2026' -SiteMap @{'tb-vc.aq.local'='SEVEN Tabuk'} `
        -BackupInfo @{ 'SEVEN Tabuk' = @{ Appliance='Cohesity'; Schedule='2:00 AM';
            Retention='15 Day - 4 Weeks - 1 Month'; Status='Healthy' } }
#>

[CmdletBinding()]
param(
    # Monthly reporting interval, e.g. -StartDate '1-September-2026' -EndDate '30-September-2026'.
    # Accepts d-MMMM-yyyy, d-MMM-yyyy, d MMMM yyyy, yyyy-MM-dd, dd/MM/yyyy. If either is omitted the
    # script prompts for it; pressing Enter at the prompt uses the previous full calendar month.
    [string]$StartDate,
    [string]$EndDate,

    # Maps a connected vCenter server (Name as shown in $global:DefaultVIServers) to a friendly
    # site label used in the dashboard. If a connected vCenter isn't in this map, its own server
    # name is used as the label - nothing is hard-coded or required. Entries here always take
    # precedence over -SiteMapPath below for the same vCenter.
    [hashtable]$SiteMap = @{},

    # Optional XML file of the same vCenter->site-label mappings, so you don't have to retype
    # -SiteMap on every run. Loaded automatically if present - see the XML shape in .NOTES.
    # Entries in -SiteMap above override a matching entry here.
    [string]$SiteMapPath = 'C:\temp\VMware_Weekly_Health_Check_SiteMap.xml',

    [string]$OutputPath = (Join-Path $PSScriptRoot "VMware_HealthCheck_Reports"),

    # ---- Data NOT available from vCenter - keyed by Site label (see .NOTES) ---------------
    # Appliance/Schedule/Retention/Status per site, plus an optional Notes reason shown when
    # Status is Warning/Critical (e.g. an expired license) - defaults reflect the current real
    # backup setup: Cohesity nightly at 2:00 AM for every site except SceneCinema, which runs Veeam at
    # 5:00 AM and is flagged Critical because its license has expired. SEVEN ALhamra is a newly
    # handed-over site whose backup management hasn't been handed over to this team yet - Status
    # 'Manual/External Required' (with a Notes reason) renders it as a distinct "not yet ours"
    # state rather than either a health status or the generic "no data supplied" panel.
    [hashtable]$BackupInfo = @{
        'SF-AQ'         = @{ Appliance = 'Cohesity'; Schedule = '2:00 AM'; Retention = '15 Day - 4 Weeks - 1 Month'; Status = 'Healthy' }
        'SEVEN Tabuk'   = @{ Appliance = 'Cohesity'; Schedule = '2:00 AM'; Retention = '15 Day - 4 Weeks - 1 Month'; Status = 'Healthy' }
        'SEVEN ABHA'    = @{ Appliance = 'Cohesity'; Schedule = '2:00 AM'; Retention = '15 Day - 4 Weeks - 1 Month'; Status = 'Healthy' }
        'SEVEN ALhamra' = @{ Status = 'Manual/External Required'; Notes = 'Site recently handed over - backup management not yet handed over to this team.' }
        'SceneCinema'   = @{ Status = 'Manual/External Required'; Hidden = $true }
        'Golf'          = @{ Status = 'Manual/External Required'; Notes = 'Newly onboarded site - backup management not yet handed over to this team.' }
    },

    # Local ESXi accounts considered normal/expected; anything extra found on a host is flagged.
    [string[]]$ExpectedLocalAccounts = @('root','dcui','vpxuser'),

    # Cluster names to skip entirely (e.g. one that's been migrated to another platform but is
    # still visible in vCenter inventory) - excluded from every section of every site's report and
    # the dashboard, as if it didn't exist. Matched by exact cluster name, case-insensitive.
    # RGL defaults on since it's already been migrated off this vCenter - override with
    # -ExcludeClusters @() to include it again, or add more names as needed.
    [string[]]$ExcludeClusters = @('RGL'),

    # Display order for site tabs/rows in the HTML dashboard (Overview always comes first,
    # regardless of this list). Any connected site NOT in this list is appended afterward,
    # alphabetically, so a new/unlisted site still appears rather than being dropped.
    [string[]]$DashboardSiteOrder = @('SF-AQ','SEVEN Tabuk','SEVEN ABHA','SEVEN ALhamra','SceneCinema','Golf'),

    # Configurable thresholds - NOT vendor/company-defined standards. Raw values are always
    # shown regardless of these; these only drive the Warning/Critical flag shown alongside them.
    [double]$CapacityWarningPct    = 80,
    [double]$CapacityCriticalPct   = 90,
    [int]$LicenseExpiryWarningDays = 30,

    # Not used by the monthly report - cluster CPU/Memory history is taken over the full
    # -StartDate/-EndDate interval instead. Kept only for parameter compatibility with the weekly script.
    [int]$PerfHistoryHours = 24,

    # 1 = HTML dashboard only, 2 = Issues Excel workbook only, 3 = both. If not supplied, an
    # interactive menu asks for it (so the script still works unattended when scripted/scheduled).
    [ValidateSet('1','2','3')]
    [string]$Mode,

    # Optional path to a previously generated Issues Excel workbook (from this or an earlier run)
    # that someone has filled in - its "Action plan"/Status/Owner columns are read back in and
    # shown on the matching Action Plan card in the dashboard (matched by Site + Object + Issue).
    [string]$ActionPlanXlsxPath
)

# Bump this on every change. Printed first thing at startup and written into the log file, so
# it's always possible to confirm exactly which script version produced a given run/report
# instead of guessing whether an old cached copy is being executed somewhere.
$ScriptBuild = '2026-10-04-01-monthly-interval'
Write-Host "VMware_Monthly_HealthCheck.ps1 - build $ScriptBuild" -ForegroundColor Magenta

$ErrorActionPreference = 'Stop'
$ScriptStart = Get-Date
$RunDate     = $ScriptStart.ToString('yyyy-MM-dd')
$Inv = [System.Globalization.CultureInfo]::InvariantCulture
$RunDateDisplay = $ScriptStart.ToString('d-MMMM-yyyy', $Inv)

# ---- Reporting interval -----------------------------------------------------------------------
$DateFormats = [string[]]@('d-MMMM-yyyy','d-MMM-yyyy','d MMMM yyyy','d MMM yyyy','yyyy-MM-dd','d/M/yyyy','dd/MM/yyyy','d.M.yyyy')
function ConvertTo-ReportDate {
    param([string]$Text, [string]$Name)
    $parsed = [datetime]::MinValue
    if ([datetime]::TryParseExact($Text.Trim(), $DateFormats, $Inv, [System.Globalization.DateTimeStyles]::None, [ref]$parsed)) {
        return $parsed.Date
    }
    throw "$Name '$Text' is not a valid date. Use e.g. 1-September-2026 or 2026-09-01."
}
$prevMonthStart = (Get-Date -Day 1).Date.AddMonths(-1)
$prevMonthEnd   = (Get-Date -Day 1).Date.AddDays(-1)
if (-not $StartDate) {
    $StartDate = Read-Host "Start date (e.g. 1-September-2026) [Enter = $($prevMonthStart.ToString('d-MMMM-yyyy', $Inv))]"
    if (-not $StartDate) { $StartDate = $prevMonthStart.ToString('d-MMMM-yyyy', $Inv) }
}
if (-not $EndDate) {
    $EndDate = Read-Host "End date   (e.g. 30-September-2026) [Enter = $($prevMonthEnd.ToString('d-MMMM-yyyy', $Inv))]"
    if (-not $EndDate) { $EndDate = $prevMonthEnd.ToString('d-MMMM-yyyy', $Inv) }
}
$PeriodStart = ConvertTo-ReportDate -Text $StartDate -Name 'StartDate'
$PeriodEnd   = ConvertTo-ReportDate -Text $EndDate -Name 'EndDate'
if ($PeriodEnd -lt $PeriodStart) { throw "EndDate ($EndDate) is before StartDate ($StartDate)." }
# Stats window: start of the first day to end of the last day, capped at "now" if the interval is still running.
$PeriodStatsStart  = $PeriodStart
$PeriodStatsFinish = $PeriodEnd.AddDays(1).AddSeconds(-1)
if ($PeriodStatsFinish -gt $ScriptStart) { $PeriodStatsFinish = $ScriptStart }
$PeriodDisplay  = "$($PeriodStart.ToString('d-MMMM-yyyy', $Inv)) to $($PeriodEnd.ToString('d-MMMM-yyyy', $Inv))"
$PeriodFileTag  = "$($PeriodStart.ToString('yyyy-MM-dd'))_to_$($PeriodEnd.ToString('yyyy-MM-dd'))"
Write-Host "Reporting period: $PeriodDisplay" -ForegroundColor Cyan
if (-not (Test-Path $OutputPath)) { New-Item -ItemType Directory -Path $OutputPath -Force | Out-Null }

if (-not $Mode) {
    Write-Host ""
    Write-Host "What would you like to generate?" -ForegroundColor Cyan
    Write-Host "  1 - Generate the VMware Monthly Health Check Dashboard"
    Write-Host "  2 - Generate the Issues Excel sheet"
    Write-Host "  3 - Generate both"
    do {
        $Mode = Read-Host "Enter 1, 2 or 3"
    } while ($Mode -notin '1','2','3')
}

# Reads a previously generated/edited Issues workbook and returns a lookup, keyed by
# "Site|Object|Issue", of each row's manually filled Action plan/Status/Owner - so a plan typed
# into an earlier Excel export can be shown back on the matching Action Plan card. The "Action
# plan" column is matched by name flexibly (case/spacing-insensitive) since it's a column a person
# typed into by hand; Site/Object/Issue/Status/Owner are read by their exact names since those come
# from this script's own export template unchanged.
function Import-ActionPlanOverrides {
    param([Parameter(Mandatory)][string]$Path)

    if (-not (Test-Path $Path)) { throw "-ActionPlanXlsxPath file not found: $Path" }
    if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
        Write-Host "ImportExcel module not found - installing it now (one-time, needs internet access)..." -ForegroundColor Yellow
        try {
            [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
            if (-not (Get-PackageProvider -Name NuGet -ListAvailable -ErrorAction SilentlyContinue)) {
                Install-PackageProvider -Name NuGet -MinimumVersion 2.8.5.201 -Scope CurrentUser -Force | Out-Null
            }
            Install-Module -Name ImportExcel -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop
        } catch {
            throw "Could not install the ImportExcel module automatically ($($_.Exception.Message)). Install it manually once: Install-Module ImportExcel -Scope CurrentUser"
        }
    }
    Import-Module ImportExcel -ErrorAction Stop

    $importedRows = @(Import-Excel -Path $Path -WorksheetName 'Issues' -StartRow 3)
    $map = @{}
    foreach ($row in $importedRows) {
        if (-not $row.Site -or -not $row.Issue) { continue }
        $planProp = $row.PSObject.Properties | Where-Object { ($_.Name -replace '\s','') -ieq 'actionplan' } | Select-Object -First 1
        $planText = if ($planProp) { [string]$planProp.Value } else { '' }
        if (-not $planText -and -not $row.Status) { continue }
        $key = "$($row.Site)|$($row.Object)|$($row.Issue)"
        $map[$key] = [pscustomobject]@{
            ActionPlan = $planText
            Status     = [string]$row.Status
        }
    }
    Write-Host "Loaded $($map.Count) action plan override(s) from: $Path" -ForegroundColor Cyan
    return $map
}

function Get-ActionPlanOverride {
    param([string]$Site, [string]$Object, [string]$Issue)
    if (-not $Global:ActionPlanOverrides -or $Global:ActionPlanOverrides.Count -eq 0) { return $null }
    $key = "$Site|$Object|$Issue"
    if ($Global:ActionPlanOverrides.ContainsKey($key)) { return $Global:ActionPlanOverrides[$key] }
    return $null
}

$Global:ActionPlanOverrides = @{}
if ($ActionPlanXlsxPath) {
    try {
        $Global:ActionPlanOverrides = Import-ActionPlanOverrides -Path $ActionPlanXlsxPath
    } catch {
        Write-Warning "Could not load -ActionPlanXlsxPath '$ActionPlanXlsxPath': $($_.Exception.Message)"
    }
}

# ---- Embedded header logos (base64 PNG, no external file dependency at runtime) ----------------
$SamiLogoBase64 = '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'
$QiddiyaLogoBase64 = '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'

# Load site-name mappings from -SiteMapPath, if present, so -SiteMap doesn't need retyping every
# run. An explicit -SiteMap entry for the same vCenter still wins - only fills in what's missing.
# Deliberately noisy either way (found/not found/loaded-what) so a filename or path mismatch shows
# up immediately here instead of only being noticeable later in the report filenames.
if (Test-Path $SiteMapPath) {
    try {
        [xml]$SiteMapXml = Get-Content -Path $SiteMapPath -Raw
        foreach ($entry in @($SiteMapXml.SiteMap.Site)) {
            if ($entry.vCenter -and $entry.Name -and -not $SiteMap.ContainsKey($entry.vCenter)) {
                $SiteMap[$entry.vCenter] = $entry.Name
            }
        }
        Write-Host "Loaded site names from $SiteMapPath" -ForegroundColor Cyan
    } catch {
        Write-Warning "Could not read -SiteMapPath '$SiteMapPath': $($_.Exception.Message) - continuing without it."
    }
} else {
    Write-Host "No site-map file found at '$SiteMapPath' - reports will use automatic/raw vCenter names unless -SiteMap is passed." -ForegroundColor Yellow
}
if ($SiteMap.Count -gt 0) {
    Write-Host "Site name mapping in effect:" -ForegroundColor Cyan
    $SiteMap.GetEnumerator() | ForEach-Object { Write-Host "  $($_.Key)  ->  $($_.Value)" -ForegroundColor Cyan }
} else {
    Write-Host "No site name mapping in effect - every report will be named after its raw vCenter connection string." -ForegroundColor Yellow
}

# ============================================================================
# 0. LOGGING / SAFE-EXECUTION HELPERS
# ============================================================================
$Global:FailureLog = [System.Collections.Generic.List[object]]::new()
$Global:AllResults = [System.Collections.Generic.List[object]]::new()
$Global:SiteClusterMap = @{}   # Site label -> ordered list of cluster names discovered.
$Global:DsPeriodCache  = @{}   # Datastore Id -> "peak%|avg%" over the reporting period.

function Write-CheckLog {
    param([string]$VCenter, [string]$Site, [string]$Object, [string]$CheckName, [string]$ErrorMessage)
    $Global:FailureLog.Add([pscustomobject]@{
        Timestamp = (Get-Date).ToString('s')
        VCenter   = $VCenter
        Site      = $Site
        Object    = $Object
        Check     = $CheckName
        Error     = $ErrorMessage
    })
    Write-Warning "[$Site/$VCenter] $CheckName on '$Object' failed: $ErrorMessage"
}

# Runs a scriptblock; on failure logs it and returns $null instead of stopping the run.
function Invoke-SafeCheck {
    param(
        [Parameter(Mandatory)][scriptblock]$Script,
        [Parameter(Mandatory)][string]$CheckName,
        [string]$VCenter = 'n/a',
        [string]$Site = 'n/a',
        [string]$ObjectName = 'n/a'
    )
    try {
        & $Script
    } catch {
        Write-CheckLog -VCenter $VCenter -Site $Site -Object $ObjectName -CheckName $CheckName -ErrorMessage $_.Exception.Message
        return $null
    }
}

function New-Finding {
    param(
        [string]$Site, [string]$VCenter, [string]$Area, [string]$Cluster, [string]$Object,
        [string]$Item, [string]$Value, [string]$Status, [string]$Notes = ''
    )
    # Area is a loose grouping used only to make report-building lookups readable:
    #   Overview | Alarms | Cluster | Host | Security | Networking | Capacity | Storage | VM
    # Status must be one of: Healthy / Warning / Critical / Information / Unable to Check / Manual/External Required
    $obj = [pscustomobject]@{
        Site    = $Site
        VCenter = $VCenter
        Area    = $Area
        Cluster = $Cluster
        Object  = $Object
        Item    = $Item
        Value   = $Value
        Status  = $Status
        Notes   = $Notes
    }
    $Global:AllResults.Add($obj) | Out-Null
}

function Get-PctStatus {
    param([double]$Pct)
    if ($Pct -ge $CapacityCriticalPct) { return 'Critical' }
    elseif ($Pct -ge $CapacityWarningPct) { return 'Warning' }
    else { return 'Healthy' }
}

# ============================================================================
# 1. PREREQUISITES / CONNECTED SESSION DISCOVERY
# ============================================================================
if (-not (Get-Module -ListAvailable -Name VMware.PowerCLI, VMware.VimAutomation.Core |
        Where-Object { $_.Name -eq 'VMware.VimAutomation.Core' })) {
    throw "VMware.PowerCLI is not installed. Run: Install-Module VMware.PowerCLI -Scope CurrentUser"
}
Import-Module VMware.VimAutomation.Core -ErrorAction SilentlyContinue

$VsanModuleAvailable = [bool](Get-Module -ListAvailable -Name VMware.VimAutomation.Vsan)
if ($VsanModuleAvailable) { Import-Module VMware.VimAutomation.Vsan -ErrorAction SilentlyContinue }

$Connections = $global:DefaultVIServers | Where-Object { $_.IsConnected }
if (-not $Connections -or $Connections.Count -eq 0) {
    throw "No connected vCenter sessions found. Connect first, e.g.:`n  Connect-VIServer tb-vc.aq.local"
}

Write-Host "Connected vCenter sessions: $($Connections.Name -join ', ')" -ForegroundColor Cyan

# ============================================================================
# 2. PER-VCENTER / PER-SITE COLLECTION
# ============================================================================
foreach ($VC in $Connections) {

    $VCName = $VC.Name
    if ($SiteMap.ContainsKey($VCName)) {
        $Site = $SiteMap[$VCName]
    } else {
        # No explicit -SiteMap entry - fall back to the friendly name configured in vCenter itself
        # (Configure > Advanced Settings > VirtualCenter.InstanceName) rather than the raw
        # connection string/IP, when one is set. -SiteMap always wins if you provide it.
        $instanceName = $null
        try {
            $instanceName = (Get-AdvancedSetting -Entity $VC -Name 'VirtualCenter.InstanceName' -ErrorAction Stop).Value
        } catch { }
        if ($instanceName) {
            $Site = $instanceName
        } elseif ($VCName -match '^\d{1,3}(\.\d{1,3}){3}$') {
            # Raw IP address - nothing shorter/friendlier to derive from it.
            $Site = $VCName
        } else {
            # No InstanceName set either - use just the short hostname (before the first dot)
            # instead of the full FQDN, e.g. "tb-dhci-vc01.seventb.local" -> "tb-dhci-vc01".
            $Site = ($VCName -split '\.')[0]
        }
    }

    Write-Host "`n=== Collecting: $Site ($VCName) ===" -ForegroundColor Green

    # --- vCenter version/build --------------------------------------------------------------
    Invoke-SafeCheck -CheckName 'vCenter version/build' -VCenter $VCName -Site $Site -ObjectName $VCName -Script {
        New-Finding -Site $Site -VCenter $VCName -Area 'Overview' -Object $VCName `
            -Item 'vCenter Version/Build' -Value "vCenter Server $($VC.Version) (Build $($VC.Build))" -Status 'Information'
    }

    # --- Licensing -----------------------------------------------------------------------------
    Invoke-SafeCheck -CheckName 'Licensing' -VCenter $VCName -Site $Site -ObjectName $VCName -Script {
        $lm = Get-View -Server $VC ($VC.ExtensionData.Content.LicenseManager)
        foreach ($lic in $lm.Licenses) {
            $expProp = $lic.Properties | Where-Object { $_.Key -eq 'expirationDate' }
            $status  = 'Information'
            $expStr  = 'No expiration / not set'
            if ($expProp) {
                $expDate = [datetime]$expProp.Value
                $expStr  = $expDate.ToString('yyyy-MM-dd')
                $daysLeft = ($expDate - (Get-Date)).Days
                # Only treat expiry as an operational risk if the license key is actually in use
                # (Used > 0). vCenter License Manager commonly retains old/replaced keys with
                # Used=0 - flagging those as Critical would be a false alarm, not a real finding.
                if ($lic.Used -gt 0) {
                    if ($daysLeft -le 0) { $status = 'Critical' }
                    elseif ($daysLeft -le $LicenseExpiryWarningDays) { $status = 'Warning' }
                    else { $status = 'Healthy' }
                } else {
                    $status = 'Information'
                }
            }
            New-Finding -Site $Site -VCenter $VCName -Area 'Overview' -Object $VCName `
                -Item "License: $($lic.Name)" -Value "Used $($lic.Used)/$($lic.Total) - Expires $expStr" -Status $status
        }
    }

    # --- Active vCenter-level alarms ----------------------------------------------------------
    Invoke-SafeCheck -CheckName 'vCenter-level alarms' -VCenter $VCName -Site $Site -ObjectName $VCName -Script {
        $rootFolder = Get-View -Server $VC $VC.ExtensionData.Content.RootFolder
        $alarms = $rootFolder.TriggeredAlarmState
        if ($alarms -and $alarms.Count -gt 0) {
            foreach ($a in $alarms) {
                $alarmDef = Get-View -Server $VC $a.Alarm
                New-Finding -Site $Site -VCenter $VCName -Area 'Alarms' -Object $VCName `
                    -Item $alarmDef.Info.Name -Value $a.OverallStatus.ToString() -Status ($a.OverallStatus.ToString().Substring(0,1).ToUpper() + $a.OverallStatus.ToString().Substring(1))
            }
        }
    }

    # --- Reporting-period events (vCenter event log, read-only) -------------------------------
    # One event collector per vCenter for the whole interval, filtered to the event types below.
    # Creating/destroying a collector is a temporary per-session object - it changes nothing in
    # vCenter configuration. Events from excluded clusters (-ExcludeClusters) are dropped.
    Invoke-SafeCheck -CheckName 'Period events' -VCenter $VCName -Site $Site -ObjectName $VCName -Script {
        # Event retention: events older than event.maxAge days are purged by vCenter, so a period
        # that starts before that cutoff will only be partially covered - flagged on the dashboard.
        $maxAge = $null
        try { $maxAge = [int](Get-AdvancedSetting -Entity $VC -Name 'event.maxAge' -ErrorAction Stop).Value } catch { }
        if ($maxAge -and $PeriodStatsStart -lt $ScriptStart.Date.AddDays(-1 * $maxAge)) {
            New-Finding -Site $Site -VCenter $VCName -Area 'Period' -Object $VCName -Item 'Period: Event Retention' `
                -Value "vCenter keeps events for $maxAge days - events before $($ScriptStart.Date.AddDays(-1 * $maxAge).ToString('d-MMMM-yyyy', $Inv)) are no longer available" -Status 'Information' | Out-Null
        }

        $eventTypes = [string[]]@(
            'AlarmStatusChangedEvent',
            'HostConnectionLostEvent','HostShutdownEvent','DasHostFailedEvent',
            'com.vmware.vc.ha.VmRestartedByHAEvent',
            'DrsVmMigratedEvent','VmMigratedEvent',
            'VmCreatedEvent','VmClonedEvent','VmDeployedEvent','VmRegisteredEvent','VmRemovedEvent',
            'BadUsernameSessionEvent'
        )
        $em = Get-View -Server $VC $VC.ExtensionData.Content.EventManager
        $spec = New-Object VMware.Vim.EventFilterSpec
        $spec.Time = New-Object VMware.Vim.EventFilterSpecByTime
        $spec.Time.BeginTime = $PeriodStatsStart.ToUniversalTime()
        $spec.Time.EndTime   = $PeriodStatsFinish.ToUniversalTime()
        $spec.EventTypeId = $eventTypes
        $collector = Get-View -Server $VC ($em.CreateCollectorForEvents($spec))
        $events = [System.Collections.Generic.List[object]]::new()
        try {
            while ($true) {
                $batch = $collector.ReadNextEvents(1000)
                if (-not $batch -or $batch.Count -eq 0) { break }
                foreach ($ev in $batch) { $events.Add($ev) }
            }
        } finally {
            try { $collector.DestroyCollector() } catch { }
        }

        $events = @($events | Where-Object {
            $cr = if ($_.ComputeResource) { $_.ComputeResource.Name } else { $null }
            -not ($cr -and ($ExcludeClusters | Where-Object { $cr -like "*$_*" }))
        })
        $typeOf = { param($ev) if ($ev.PSObject.Properties['EventTypeId'] -and $ev.EventTypeId) { $ev.EventTypeId } else { $ev.GetType().Name } }
        $byType = @{}
        foreach ($ev in $events) {
            $t = & $typeOf $ev
            if (-not $byType.ContainsKey($t)) { $byType[$t] = [System.Collections.Generic.List[object]]::new() }
            $byType[$t].Add($ev)
        }
        $get = { param([string[]]$Types) @(foreach ($t in $Types) { if ($byType.ContainsKey($t)) { $byType[$t] } }) }

        # Alarms that went Red/Yellow during the period, grouped per alarm + object.
        $alarmEvents = @(& $get 'AlarmStatusChangedEvent' | Where-Object { $_.To -in 'red','yellow' })
        foreach ($g in ($alarmEvents | Group-Object { "$($_.Alarm.Name)`t$($_.Entity.Name)" })) {
            $first = $g.Group | Sort-Object CreatedTime -Descending | Select-Object -First 1
            $redCount = @($g.Group | Where-Object { $_.To -eq 'red' }).Count
            $last = ([datetime]$first.CreatedTime).ToLocalTime().ToString('d-MMM-yyyy HH:mm', $Inv)
            New-Finding -Site $Site -VCenter $VCName -Area 'Period' -Object $first.Entity.Name -Item 'Period Alarm' `
                -Value "$($first.Alarm.Name)|$($g.Count)|$redCount|$last" -Status 'Information' | Out-Null
        }
        New-Finding -Site $Site -VCenter $VCName -Area 'Period' -Object $VCName -Item 'Period: Alarms Critical' -Value @($alarmEvents | Where-Object { $_.To -eq 'red' }).Count -Status 'Information' | Out-Null
        New-Finding -Site $Site -VCenter $VCName -Area 'Period' -Object $VCName -Item 'Period: Alarms Warning'  -Value @($alarmEvents | Where-Object { $_.To -eq 'yellow' }).Count -Status 'Information' | Out-Null

        # Host outages / HA activity - one Warning per affected host/VM so it lands in the Action Plan.
        $hostDown = @(& $get 'HostConnectionLostEvent','DasHostFailedEvent')
        foreach ($g in ($hostDown | Group-Object { if ($_.Host) { $_.Host.Name } else { 'Unknown host' } })) {
            $last = ([datetime]($g.Group | Sort-Object CreatedTime -Descending | Select-Object -First 1).CreatedTime).ToLocalTime().ToString('d-MMM-yyyy HH:mm', $Inv)
            New-Finding -Site $Site -VCenter $VCName -Area 'Period' -Object $g.Name -Item 'Host Connection Lost (Period)' `
                -Value "$($g.Count) event(s), last on $last" -Status 'Warning' -Notes 'Host lost connection to vCenter / was declared failed by HA during the reporting period.' | Out-Null
        }
        $haRestarts = @(& $get 'com.vmware.vc.ha.VmRestartedByHAEvent')
        if ($haRestarts.Count -gt 0) {
            New-Finding -Site $Site -VCenter $VCName -Area 'Period' -Object $VCName -Item 'HA VM Restarts (Period)' `
                -Value "$($haRestarts.Count) VM restart(s): $((@($haRestarts | ForEach-Object { $_.Vm.Name } | Select-Object -Unique) | Select-Object -First 10) -join ', ')" `
                -Status 'Warning' -Notes 'vSphere HA restarted VMs after a host failure - review the root cause.' | Out-Null
        }
        New-Finding -Site $Site -VCenter $VCName -Area 'Period' -Object $VCName -Item 'Period: Host Outages'  -Value $hostDown.Count -Status 'Information' | Out-Null
        New-Finding -Site $Site -VCenter $VCName -Area 'Period' -Object $VCName -Item 'Period: Host Shutdowns' -Value @(& $get 'HostShutdownEvent').Count -Status 'Information' | Out-Null
        New-Finding -Site $Site -VCenter $VCName -Area 'Period' -Object $VCName -Item 'Period: HA Restarts'   -Value $haRestarts.Count -Status 'Information' | Out-Null
        New-Finding -Site $Site -VCenter $VCName -Area 'Period' -Object $VCName -Item 'Period: vMotions'      -Value @(& $get 'DrsVmMigratedEvent','VmMigratedEvent').Count -Status 'Information' | Out-Null
        New-Finding -Site $Site -VCenter $VCName -Area 'Period' -Object $VCName -Item 'Period: VMs Added'     -Value @(& $get 'VmCreatedEvent','VmClonedEvent','VmDeployedEvent','VmRegisteredEvent').Count -Status 'Information' | Out-Null
        New-Finding -Site $Site -VCenter $VCName -Area 'Period' -Object $VCName -Item 'Period: VMs Removed'   -Value @(& $get 'VmRemovedEvent').Count -Status 'Information' | Out-Null
        New-Finding -Site $Site -VCenter $VCName -Area 'Period' -Object $VCName -Item 'Period: Failed Logins' -Value @(& $get 'BadUsernameSessionEvent').Count -Status 'Information' | Out-Null
    }

    # --- Discover clusters ---------------------------------------------------------------------
    $Clusters = Invoke-SafeCheck -CheckName 'Cluster discovery' -VCenter $VCName -Site $Site -ObjectName $VCName -Script {
        $allClusters = Get-Cluster -Server $VC
        # Substring match rather than exact equality - a trailing space, prefix, or suffix in the
        # real cluster name (e.g. "RGL-01" or "SceneCinema_RGL") would silently defeat an exact match, and
        # exclusion failing SILENTLY is worse than it matching a little too broadly.
        $kept = $allClusters | Where-Object {
            $clusterName = $_.Name
            -not ($ExcludeClusters | Where-Object { $clusterName -like "*$_*" })
        }
        $excluded = @($allClusters | Where-Object { $_.Name -notin $kept.Name })
        if ($excluded.Count -gt 0) {
            Write-Host "  Excluding cluster(s) for $Site : $($excluded.Name -join ', ')" -ForegroundColor Yellow
        }
        $kept
    }
    if (-not $Clusters) { continue }

    foreach ($Cluster in $Clusters) {
        $ClusterName = $Cluster.Name
        Write-Host "  - Cluster: $ClusterName"

        if (-not $Global:SiteClusterMap.ContainsKey($Site)) { $Global:SiteClusterMap[$Site] = [System.Collections.Generic.List[string]]::new() }
        $Global:SiteClusterMap[$Site].Add($ClusterName)

        # HA / DRS
        Invoke-SafeCheck -CheckName 'HA/DRS status' -VCenter $VCName -Site $Site -ObjectName $ClusterName -Script {
            New-Finding -Site $Site -VCenter $VCName -Area 'Cluster' -Cluster $ClusterName -Object $ClusterName `
                -Item 'vSphere HA' -Value $Cluster.HAEnabled -Status $(if ($Cluster.HAEnabled) {'Healthy'} else {'Warning'})
            New-Finding -Site $Site -VCenter $VCName -Area 'Cluster' -Cluster $ClusterName -Object $ClusterName `
                -Item 'vSphere DRS' -Value $Cluster.DrsEnabled -Status $(if ($Cluster.DrsEnabled) {'Healthy'} else {'Warning'})
        }

        # Cluster-level alarms
        Invoke-SafeCheck -CheckName 'Cluster alarms' -VCenter $VCName -Site $Site -ObjectName $ClusterName -Script {
            $alarms = $Cluster.ExtensionData.TriggeredAlarmState
            if ($alarms -and $alarms.Count -gt 0) {
                foreach ($a in $alarms) {
                    $alarmDef = Get-View -Server $VC $a.Alarm
                    New-Finding -Site $Site -VCenter $VCName -Area 'Alarms' -Cluster $ClusterName -Object $ClusterName `
                        -Item $alarmDef.Info.Name -Value $a.OverallStatus.ToString() -Status ($a.OverallStatus.ToString().Substring(0,1).ToUpper() + $a.OverallStatus.ToString().Substring(1))
                }
            }
        }

        # --- Hosts in this cluster ---
        $Hosts = Invoke-SafeCheck -CheckName 'Host discovery' -VCenter $VCName -Site $Site -ObjectName $ClusterName -Script {
            Get-VMHost -Server $VC -Location $Cluster
        }
        if (-not $Hosts) { continue }

        $HostVersions = @()

        foreach ($VMHost in $Hosts) {
            $HName = $VMHost.Name
            $HostVersions += "$($VMHost.Version) build $($VMHost.Build)"

            Invoke-SafeCheck -CheckName 'Host connection state' -VCenter $VCName -Site $Site -ObjectName $HName -Script {
                $ok = $VMHost.ConnectionState -eq 'Connected'
                New-Finding -Site $Site -VCenter $VCName -Area 'Host' -Cluster $ClusterName -Object $HName `
                    -Item 'Connection State' -Value $VMHost.ConnectionState -Status $(if ($ok) {'Healthy'} else {'Critical'})
            }

            Invoke-SafeCheck -CheckName 'Host alarms' -VCenter $VCName -Site $Site -ObjectName $HName -Script {
                $alarms = $VMHost.ExtensionData.TriggeredAlarmState
                if ($alarms -and $alarms.Count -gt 0) {
                    foreach ($a in $alarms) {
                        $alarmDef = Get-View -Server $VC $a.Alarm
                        New-Finding -Site $Site -VCenter $VCName -Area 'Alarms' -Cluster $ClusterName -Object $HName `
                            -Item $alarmDef.Info.Name -Value $a.OverallStatus.ToString() -Status ($a.OverallStatus.ToString().Substring(0,1).ToUpper() + $a.OverallStatus.ToString().Substring(1))
                    }
                }
            }

            # Secure Boot - via TPM Attestation (Summary.TpmAttestation), NOT the EsxCli encryption
            # "RequireSecureBoot" flag: that flag is an encryption-subsystem policy requirement,
            # not the host's actual live Secure Boot state, and reads false on every host
            # regardless of real BIOS state. TPM Attestation reflects the measured boot chain -
            # the same data vCenter's own Cluster > Monitor > Attestation report shows.
            Invoke-SafeCheck -CheckName 'Secure Boot' -VCenter $VCName -Site $Site -ObjectName $HName -Script {
                $att = $VMHost.ExtensionData.Summary.TpmAttestation
                if (-not $att) {
                    New-Finding -Site $Site -VCenter $VCName -Area 'Security' -Cluster $ClusterName -Object $HName `
                        -Item 'Secure Boot' -Value 'No TPM' -Status 'Information' -Notes 'No TPM 2.0 present on this host - Secure Boot attestation not available.'
                } else {
                    $passed = $att.Status -eq 'accepted'
                    $msg = if ($att.Message) { $att.Message.Message } else { '' }
                    New-Finding -Site $Site -VCenter $VCName -Area 'Security' -Cluster $ClusterName -Object $HName `
                        -Item 'Secure Boot' -Value $(if ($passed) { 'true' } else { 'false' }) -Status $(if ($passed) { 'Healthy' } else { 'Warning' }) -Notes $msg
                }
            }

            # Local ESXi users - via esxcli (API-based, no SSH)
            Invoke-SafeCheck -CheckName 'Local ESXi users' -VCenter $VCName -Site $Site -ObjectName $HName -Script {
                $esxcli = Get-EsxCli -VMHost $VMHost -Server $VC -V2
                $accts = $esxcli.system.account.list.Invoke() | ForEach-Object { $_.UserID }
                $unexpected = $accts | Where-Object { $_ -notin $ExpectedLocalAccounts }
                New-Finding -Site $Site -VCenter $VCName -Area 'Security' -Cluster $ClusterName -Object $HName `
                    -Item 'Local Accounts' -Value ($accts -join ', ') -Status $(if ($unexpected) {'Warning'} else {'Healthy'}) `
                    -Notes $(if ($unexpected) { "Unexpected account(s): $($unexpected -join ', ') - review membership manually." } else { '' })
            }

            # Syslog
            Invoke-SafeCheck -CheckName 'Syslog config' -VCenter $VCName -Site $Site -ObjectName $HName -Script {
                # Get-VMHostSysLogServer can wrongly report "Not configured" even though vCenter's own
                # Advanced System Settings shows Syslog.global.logHost populated (seen with multiple or
                # non-standard remote host entries it fails to parse) - read that setting directly
                # instead, since it's exactly what the vCenter UI shows under Configure > System >
                # Advanced System Settings.
                $syslogSetting = Get-AdvancedSetting -Server $VC -Entity $VMHost -Name 'Syslog.global.logHost' -ErrorAction Stop
                $syslogValue = $syslogSetting.Value
                $configured = -not [string]::IsNullOrWhiteSpace($syslogValue)
                New-Finding -Site $Site -VCenter $VCName -Area 'Security' -Cluster $ClusterName -Object $HName `
                    -Item 'Syslog' -Value $(if ($configured) { $syslogValue } else { 'Not configured' }) `
                    -Status $(if ($configured) {'Healthy'} else {'Warning'})
            }

            # Syslog log directory (local/persistent storage path for log files on the host)
            Invoke-SafeCheck -CheckName 'Syslog log directory' -VCenter $VCName -Site $Site -ObjectName $HName -Script {
                $logDirSetting = Get-AdvancedSetting -Server $VC -Entity $VMHost -Name 'Syslog.global.logDir' -ErrorAction Stop
                $logDirValue = $logDirSetting.Value
                $configured = -not [string]::IsNullOrWhiteSpace($logDirValue)
                New-Finding -Site $Site -VCenter $VCName -Area 'Security' -Cluster $ClusterName -Object $HName `
                    -Item 'Syslog Log Directory' -Value $(if ($configured) { $logDirValue } else { 'Not configured' }) `
                    -Status $(if ($configured) {'Healthy'} else {'Warning'})
            }

            # Physical NICs / redundancy
            Invoke-SafeCheck -CheckName 'Physical NICs' -VCenter $VCName -Site $Site -ObjectName $HName -Script {
                $pnics = @(Get-VMHostNetworkAdapter -Server $VC -VMHost $VMHost -Physical)
                $up = @($pnics | Where-Object { $_.BitRatePerSec -gt 0 })
                New-Finding -Site $Site -VCenter $VCName -Area 'Networking' -Cluster $ClusterName -Object $HName `
                    -Item 'Physical NIC Redundancy' -Value "$($pnics.Count) total, $($up.Count) linked up" `
                    -Status $(if ($pnics.Count -ge 2 -and $up.Count -ge 2) {'Healthy'} else {'Warning'})
            }

            # NIC error/drop counters via performance manager (safe, no SSH). Summed over the whole
            # reporting period when vCenter keeps these counters historically (statistics level 2+);
            # otherwise falls back to the live (real-time) value and says so in Notes.
            Invoke-SafeCheck -CheckName 'NIC error counters' -VCenter $VCName -Site $Site -ObjectName $HName -Script {
                $nicCounters = 'net.errorsRx.summation','net.errorsTx.summation','net.droppedRx.summation','net.droppedTx.summation'
                $stat = $null; $nicNote = 'Total over the reporting period.'
                try { $stat = Get-Stat -Server $VC -Entity $VMHost -Stat $nicCounters -Start $PeriodStatsStart -Finish $PeriodStatsFinish -ErrorAction Stop } catch { }
                if (-not $stat) {
                    $stat = Get-Stat -Server $VC -Entity $VMHost -Stat $nicCounters -Realtime -MaxSamples 1 -ErrorAction Stop
                    $nicNote = 'Live value only - vCenter statistics level is below 2, so NIC error history is not kept for the period.'
                }
                if ($stat) {
                    $total = ($stat | Measure-Object -Property Value -Sum).Sum
                    New-Finding -Site $Site -VCenter $VCName -Area 'Networking' -Cluster $ClusterName -Object $HName `
                        -Item 'NIC Errors/Drops' -Value $total -Status $(if ($total -eq 0) {'Healthy'} else {'Warning'}) -Notes $nicNote
                }
            }

            # Host reboots during the period (last boot time falls inside the interval)
            Invoke-SafeCheck -CheckName 'Host boot time' -VCenter $VCName -Site $Site -ObjectName $HName -Script {
                $boot = $VMHost.ExtensionData.Runtime.BootTime
                if ($boot) {
                    $bootLocal = ([datetime]$boot).ToLocalTime()
                    if ($bootLocal -ge $PeriodStatsStart -and $bootLocal -le $PeriodStatsFinish) {
                        New-Finding -Site $Site -VCenter $VCName -Area 'Period' -Cluster $ClusterName -Object $HName `
                            -Item 'Host Reboot (Period)' -Value $bootLocal.ToString('d-MMM-yyyy HH:mm', $Inv) -Status 'Information' | Out-Null
                    }
                }
            }
        } # end per-host

        # ESXi version consistency across the cluster
        $DistinctVersions = @($HostVersions | Select-Object -Unique)
        New-Finding -Site $Site -VCenter $VCName -Area 'Host' -Cluster $ClusterName -Object $ClusterName `
            -Item 'Version Consistency' -Value ($DistinctVersions -join ' | ') -Status $(if ($DistinctVersions.Count -le 1) {'Healthy'} else {'Warning'})

        # Host Configuration Summary row for this cluster (Host Count | Version | Build | Status)
        Invoke-SafeCheck -CheckName 'Host configuration summary' -VCenter $VCName -Site $Site -ObjectName $ClusterName -Script {
            $verBuild = ($Hosts | Select-Object -First 1)
            $connStatus = if (($Hosts | Where-Object { $_.ConnectionState -ne 'Connected' })) { 'Warning' } else { 'Healthy' }
            $status = if ($DistinctVersions.Count -gt 1) { 'Warning' } else { $connStatus }
            New-Finding -Site $Site -VCenter $VCName -Area 'Host' -Cluster $ClusterName -Object $ClusterName `
                -Item 'Host Configuration Summary' -Value "$($Hosts.Count)|$($verBuild.Version)|$($verBuild.Build)" -Status $status
        }

        # Cluster CPU/Memory capacity - historical stats over the configured window
        Invoke-SafeCheck -CheckName 'Cluster CPU/Mem capacity (historical)' -VCenter $VCName -Site $Site -ObjectName $ClusterName -Script {
            $cpuStat = Get-Stat -Server $VC -Entity $Cluster -Stat 'cpu.usage.average' -Start $PeriodStatsStart -Finish $PeriodStatsFinish -ErrorAction Stop
            $memStat = Get-Stat -Server $VC -Entity $Cluster -Stat 'mem.usage.average' -Start $PeriodStatsStart -Finish $PeriodStatsFinish -ErrorAction Stop

            $cpuTotalMHz = ($Hosts | Measure-Object -Property CpuTotalMhz -Sum).Sum
            $memTotalMB  = ($Hosts | Measure-Object -Property MemoryTotalMB -Sum).Sum
            $avgCpuPct = if ($cpuStat) { ($cpuStat | Measure-Object -Property Value -Average).Average } else { $null }
            $avgMemPct = if ($memStat) { ($memStat | Measure-Object -Property Value -Average).Average } else { $null }
            $peakCpuPct = if ($cpuStat) { ($cpuStat | Measure-Object -Property Value -Maximum).Maximum } else { $null }
            $peakMemPct = if ($memStat) { ($memStat | Measure-Object -Property Value -Maximum).Maximum } else { $null }

            # Value = capacity | period average % | period peak % (status is driven by the average).
            New-Finding -Site $Site -VCenter $VCName -Area 'Capacity' -Cluster $ClusterName -Object $ClusterName `
                -Item 'CPU' -Value "$cpuTotalMHz|$avgCpuPct|$peakCpuPct" -Status $(if ($avgCpuPct -ne $null) { Get-PctStatus $avgCpuPct } else { 'Unable to Check' })
            New-Finding -Site $Site -VCenter $VCName -Area 'Capacity' -Cluster $ClusterName -Object $ClusterName `
                -Item 'Memory' -Value "$memTotalMB|$avgMemPct|$peakMemPct" -Status $(if ($avgMemPct -ne $null) { Get-PctStatus $avgMemPct } else { 'Unable to Check' })
        }

        # Datastores in this cluster
        Invoke-SafeCheck -CheckName 'Datastore health/capacity' -VCenter $VCName -Site $Site -ObjectName $ClusterName -Script {
            $datastores = Get-Datastore -Server $VC -RelatedObject $Cluster
            foreach ($ds in $datastores) {
                $usedPct = if ($ds.CapacityGB -gt 0) { (($ds.CapacityGB - $ds.FreeSpaceGB) / $ds.CapacityGB) * 100 } else { 0 }
                $accessible = $ds.ExtensionData.Summary.Accessible
                $status = if (-not $accessible) { 'Critical' } else { Get-PctStatus $usedPct }
                New-Finding -Site $Site -VCenter $VCName -Area 'Storage' -Cluster $ClusterName -Object $ds.Name `
                    -Item 'Datastore' -Value "$($ds.CapacityGB)|$($ds.FreeSpaceGB)|$accessible" -Status $status

                # Peak / average used % over the reporting period from vCenter's datastore history
                # (disk.used.latest / disk.capacity.latest, KB). Cached per datastore so one shared
                # by several clusters is only queried once. Information only - the current-usage
                # status above already drives the risk count, so this never double-counts it.
                if (-not $Global:DsPeriodCache.ContainsKey($ds.Id)) {
                    $peakText = '|'
                    try {
                        $dsStat = Get-Stat -Server $VC -Entity $ds -Stat 'disk.used.latest','disk.capacity.latest' -Start $PeriodStatsStart -Finish $PeriodStatsFinish -ErrorAction Stop
                        $pcts = @($dsStat | Group-Object Timestamp | ForEach-Object {
                            $u = ($_.Group | Where-Object { $_.MetricId -eq 'disk.used.latest' } | Select-Object -First 1).Value
                            $c = ($_.Group | Where-Object { $_.MetricId -eq 'disk.capacity.latest' } | Select-Object -First 1).Value
                            if (-not $c) { $c = $ds.CapacityGB * 1MB }
                            if ($u -ne $null -and $c -gt 0) { ($u / $c) * 100 }
                        })
                        if ($pcts.Count -gt 0) {
                            $peakText = "$(($pcts | Measure-Object -Maximum).Maximum)|$(($pcts | Measure-Object -Average).Average)"
                        }
                    } catch { }
                    $Global:DsPeriodCache[$ds.Id] = $peakText
                }
                New-Finding -Site $Site -VCenter $VCName -Area 'Storage' -Cluster $ClusterName -Object $ds.Name `
                    -Item 'Datastore Period' -Value $Global:DsPeriodCache[$ds.Id] -Status 'Information' | Out-Null
            }
        }

        # vSAN (only if the cluster actually has vSAN enabled and the module is available)
        Invoke-SafeCheck -CheckName 'vSAN health/capacity' -VCenter $VCName -Site $Site -ObjectName $ClusterName -Script {
            if (-not $Cluster.VsanEnabled) { return }
            New-Finding -Site $Site -VCenter $VCName -Area 'Storage' -Cluster $ClusterName -Object $ClusterName `
                -Item 'vSAN Enabled' -Value 'True' -Status 'Information'
            if (-not $VsanModuleAvailable) {
                New-Finding -Site $Site -VCenter $VCName -Area 'Storage' -Cluster $ClusterName -Object $ClusterName `
                    -Item 'vSAN Health/Capacity' -Value 'n/a' -Status 'Unable to Check' `
                    -Notes 'VMware.VimAutomation.Vsan module not installed on this laptop.'
                return
            }
            $space = Get-VsanSpaceUsage -Server $VC -Cluster $Cluster -ErrorAction Stop
            $usedPct = if ($space.CapacityGB -gt 0) { ($space.UsedGB / $space.CapacityGB) * 100 } else { 0 }
            New-Finding -Site $Site -VCenter $VCName -Area 'Storage' -Cluster $ClusterName -Object $ClusterName `
                -Item 'vSAN Capacity' -Value "$($space.CapacityGB)|$($space.UsedGB)" -Status (Get-PctStatus $usedPct)
        }

        # VM inventory / guest OS distribution
        Invoke-SafeCheck -CheckName 'VM inventory' -VCenter $VCName -Site $Site -ObjectName $ClusterName -Script {
            $vms = @(Get-VM -Server $VC -Location $Cluster)
            New-Finding -Site $Site -VCenter $VCName -Area 'VM' -Cluster $ClusterName -Object $ClusterName `
                -Item 'VM Count' -Value $vms.Count -Status 'Information'
            # Config.GuestFullName (the "Guest OS" type configured on the VM) is what vCenter's own
            # UI displays and what a human cross-checking the inventory will see - preferred over
            # Guest.OSFullName (the live value VMware Tools currently reports), which can disagree
            # with the configured type when a VM's guest OS was upgraded in place without updating
            # its VM settings, or when Tools is outdated/stopped.
            $osDist = $vms | Group-Object { if ($_.ExtensionData.Config.GuestFullName) { $_.ExtensionData.Config.GuestFullName } else { $_.Guest.OSFullName } }
            foreach ($g in $osDist) {
                New-Finding -Site $Site -VCenter $VCName -Area 'VM' -Cluster $ClusterName -Object $g.Name `
                    -Item 'Guest OS' -Value $g.Count -Status 'Information'
            }
        }

        # vDS / port groups / VLAN / teaming / MTU for this cluster's hosts
        Invoke-SafeCheck -CheckName 'vDS/networking config' -VCenter $VCName -Site $Site -ObjectName $ClusterName -Script {
            $vdSwitches = Get-VDSwitch -Server $VC -VMHost $Hosts -ErrorAction SilentlyContinue | Select-Object -Unique
            foreach ($vds in $vdSwitches) {
                New-Finding -Site $Site -VCenter $VCName -Area 'Networking' -Cluster $ClusterName -Object $vds.Name `
                    -Item 'vDS' -Value $vds.Mtu -Status 'Information'
                # Excludes the auto-generated uplink port group every vDS gets (e.g. "...-DVUplinks-...").
                # It's switch infrastructure carrying a full VLAN trunk range for the physical NICs,
                # not an application/server VLAN - counting it inflated the VLAN total. Belt-and-braces:
                # check both the IsUplink flag AND the standard DVUplinks naming, since IsUplink has
                # been observed unreliable on at least one third-party-managed vDS (e.g. Apstra).
                $pgs = Get-VDPortgroup -Server $VC -VDSwitch $vds | Where-Object { -not $_.IsUplink -and $_.Name -notmatch '-DVUplinks-' }
                foreach ($pg in $pgs) {
                    # Regular port groups expose .VlanId as a plain int - only these count as one
                    # "configured VLAN" below. Private VLAN port groups use .PvlanId instead, and
                    # trunk port groups expose a range - both are shown per-port-group for visibility
                    # but deliberately excluded from the VLAN count itself, since a trunk range isn't
                    # one countable VLAN (this is also a second, independent guard against any
                    # remaining uplink-like port group that slips past the IsUplink/name filter above).
                    $vlanCfg = $pg.ExtensionData.Config.DefaultPortConfig.Vlan
                    $isSingleVlan = $null -ne $vlanCfg.VlanId -and $vlanCfg.VlanId -is [int]
                    $vlan = if ($isSingleVlan) { $vlanCfg.VlanId }
                        elseif ($vlanCfg.PvlanId) { "PVLAN $($vlanCfg.PvlanId)" }
                        elseif ($vlanCfg.VlanId) { "Trunk " + (($vlanCfg.VlanId | ForEach-Object { "$($_.Start)-$($_.End)" }) -join ',') }
                        else { $null }
                    $teaming = $pg.ExtensionData.Config.DefaultPortConfig.UplinkTeamingPolicy.Policy.Value
                    New-Finding -Site $Site -VCenter $VCName -Area 'Networking' -Cluster $ClusterName -Object $pg.Name `
                        -Item 'Port Group' -Value "$vlan|$teaming|$isSingleVlan" -Status 'Information'
                }
            }
            $distinctMtu = @($vdSwitches | Select-Object -ExpandProperty Mtu -Unique)
            if ($distinctMtu.Count -gt 1) {
                New-Finding -Site $Site -VCenter $VCName -Area 'Networking' -Cluster $ClusterName -Object $ClusterName `
                    -Item 'MTU Consistency' -Value ($distinctMtu -join ' vs ') -Status 'Warning' `
                    -Notes 'Distributed switches in this cluster are not configured with matching MTU - verify this is intentional.'
            }
        }

    } # end per-cluster
} # end per-vCenter

# ============================================================================
# 3. DASHBOARD GENERATION HELPERS
# ============================================================================
function Get-WorstStatus {
    param([string[]]$Statuses)
    $order = @{ 'Critical' = 5; 'Warning' = 4; 'Unable to Check' = 3; 'Manual/External Required' = 2; 'Healthy' = 1; 'Information' = 0 }
    if (-not $Statuses -or $Statuses.Count -eq 0) { return 'Healthy' }
    return ($Statuses | Sort-Object { $order[$_] } -Descending | Select-Object -First 1)
}

# A handful of Item values are internally pipe-delimited (e.g. Capacity's "1234|56.7" or Storage's
# "capGB|freeGB|accessible") so New-Finding's caller can pack a few raw numbers in without adding
# dedicated columns - fine for the aggregation code that already knows the shape, but unreadable if
# shown to a person as-is. The Action Plan is the one place a raw Finding.Value reaches the page
# directly, so this decodes those specific Items back into plain text; everything else (MTU
# Consistency, Syslog, Local Accounts, etc.) already stores a human-readable Value and passes through.
function Get-ActionItemDisplayValue {
    param([string]$Item, [string]$Value)
    switch ($Item) {
        'CPU' {
            $p = $Value -split '\|'
            if ($p.Count -ge 2 -and $p[1]) { return ("{0:N1}% CPU usage" -f [double]$p[1]) }
        }
        'Memory' {
            $p = $Value -split '\|'
            if ($p.Count -ge 2 -and $p[1]) { return ("{0:N1}% Memory usage" -f [double]$p[1]) }
        }
        'Datastore' {
            $p = $Value -split '\|'
            if ($p.Count -ge 2) {
                $capGB = [double]$p[0]; $freeGB = [double]$p[1]
                $usedPct = if ($capGB -gt 0) { (($capGB - $freeGB) / $capGB) * 100 } else { 0 }
                return ("{0:N1}% used ({1:N2} GB free of {2:N0} GB)" -f $usedPct, $freeGB, $capGB)
            }
        }
        'vSphere HA'  { if ($Value -eq 'False') { return 'Turned OFF' } }
        'vSphere DRS' { if ($Value -eq 'False') { return 'Turned OFF' } }
    }
    return $Value
}

# Escapes text for safe inclusion in the HTML dashboard - avoids any dependency on
# System.Web (not guaranteed loaded) for a handful of characters that matter here.
function ConvertTo-HtmlSafe {
    param([string]$Text)
    if (-not $Text) { return '' }
    return $Text -replace '&','&amp;' -replace '<','&lt;' -replace '>','&gt;' -replace '"','&quot;'
}

# Computes every per-site aggregate the HTML dashboard needs (health status, risk counts,
# host/VM/cluster counts, DRS/HA, capacity, full datastore list, OS distribution, networking
# detail, security/compliance detail, backup detail, itemized action-plan findings) directly from
# $Global:AllResults. Appliance health and hardware-sensor data are never referenced here - those
# checks are not collected at all.
function Get-SiteDashboardSummary {
    param([string]$SiteLabel)
    $SiteFindings = $Global:AllResults | Where-Object { $_.Site -eq $SiteLabel }
    if (-not $SiteFindings) { return $null }

    $CritCount   = @($SiteFindings | Where-Object { $_.Status -eq 'Critical' }).Count
    $WarnCount   = @($SiteFindings | Where-Object { $_.Status -eq 'Warning' }).Count
    $UnableCount = @($SiteFindings | Where-Object { $_.Status -in 'Unable to Check','Manual/External Required' }).Count
    $OverallHealth = if ($CritCount -gt 0) { 'Critical' } elseif ($WarnCount -gt 0) { 'Warning' } else { 'Healthy' }

    $VcVersionItem = $SiteFindings | Where-Object { $_.Item -eq 'vCenter Version/Build' } | Select-Object -First 1
    $VCenterVersionText = if ($VcVersionItem) { $VcVersionItem.Value } else { 'n/a' }

    $AllHostFindings = $SiteFindings | Where-Object { $_.Area -eq 'Host' -and $_.Item -eq 'Host Configuration Summary' }
    $HostCountTotal = 0
    $HostVersionsAll = @()
    foreach ($hf in $AllHostFindings) {
        $parts = $hf.Value -split '\|'
        $HostCountTotal += [int]$parts[0]
        $HostVersionsAll += "$($parts[1]) ($($parts[2]))"
    }
    $EsxiVersionDisplay = ($HostVersionsAll | Select-Object -Unique) -join ', '

    $VmCountTotal = 0
    foreach ($g in ($SiteFindings | Where-Object { $_.Area -eq 'VM' -and $_.Item -eq 'Guest OS' })) {
        $VmCountTotal += [int]$g.Value
    }

    $ClusterNames = @(if ($Global:SiteClusterMap.ContainsKey($SiteLabel)) { $Global:SiteClusterMap[$SiteLabel] } else { @() })
    $ClusterCount = $ClusterNames.Count

    # Same "ON unless any cluster explicitly reports False" logic used everywhere else in this
    # script - keeps every DRS/HA read in perfect agreement across the dashboard.
    $drsAll = ($SiteFindings | Where-Object { $_.Item -eq 'vSphere DRS' })
    $haAll  = ($SiteFindings | Where-Object { $_.Item -eq 'vSphere HA' })
    $drsOn = [bool]($drsAll) -and -not ($drsAll | Where-Object { $_.Value -eq 'False' })
    $haOn  = [bool]($haAll)  -and -not ($haAll  | Where-Object { $_.Value -eq 'False' })

    # Capacity - same capacity-weighted average formula used throughout this script.
    $capFindings = $SiteFindings | Where-Object { $_.Area -eq 'Capacity' }
    $cpuCapTotal = 0.0; $cpuUsedTotal = 0.0
    $memCapTotal = 0.0; $memUsedTotal = 0.0
    foreach ($cf in ($capFindings | Where-Object { $_.Item -eq 'CPU' })) {
        $p = $cf.Value -split '\|'; $cap = [double]$p[0]; $cpuCapTotal += $cap
        if ($p[1] -and $p[1] -ne '') { $cpuUsedTotal += ($cap * [double]$p[1] / 100) }
    }
    foreach ($cf in ($capFindings | Where-Object { $_.Item -eq 'Memory' })) {
        $p = $cf.Value -split '\|'; $cap = [double]$p[0]; $memCapTotal += $cap
        if ($p[1] -and $p[1] -ne '') { $memUsedTotal += ($cap * [double]$p[1] / 100) }
    }
    $cpuUsagePct = if ($cpuCapTotal -gt 0) { ($cpuUsedTotal / $cpuCapTotal) * 100 } else { $null }
    $memUsagePct = if ($memCapTotal -gt 0) { ($memUsedTotal / $memCapTotal) * 100 } else { $null }
    # Highest single-cluster peak during the period (peaks of different clusters don't coincide,
    # so they are not averaged - the worst one is shown).
    $cpuPeaks = @($capFindings | Where-Object { $_.Item -eq 'CPU' } | ForEach-Object { ($_.Value -split '\|')[2] } | Where-Object { $_ } | ForEach-Object { [double]$_ })
    $memPeaks = @($capFindings | Where-Object { $_.Item -eq 'Memory' } | ForEach-Object { ($_.Value -split '\|')[2] } | Where-Object { $_ } | ForEach-Object { [double]$_ })
    $cpuPeakPct = if ($cpuPeaks.Count -gt 0) { ($cpuPeaks | Measure-Object -Maximum).Maximum } else { $null }
    $memPeakPct = if ($memPeaks.Count -gt 0) { ($memPeaks | Measure-Object -Maximum).Maximum } else { $null }

    # Reporting-period events (vCenter event log) - see 'Period events' in the collection section.
    $periodCount = {
        param([string]$Item)
        $f = $SiteFindings | Where-Object { $_.Item -eq $Item } | Select-Object -First 1
        if ($f) { [int]$f.Value } else { $null }
    }
    $PeriodEventsCollected = [bool]($SiteFindings | Where-Object { $_.Item -eq 'Period: Alarms Critical' })
    $PeriodAlarms = @($SiteFindings | Where-Object { $_.Item -eq 'Period Alarm' } | ForEach-Object {
        $p = $_.Value -split '\|'
        [pscustomobject]@{ Alarm = $p[0]; Object = $_.Object; Count = [int]$p[1]; Red = [int]$p[2]; Last = $p[3] }
    } | Sort-Object @{Expression = 'Red'; Descending = $true}, @{Expression = 'Count'; Descending = $true})
    $retentionF = $SiteFindings | Where-Object { $_.Item -eq 'Period: Event Retention' } | Select-Object -First 1
    $HostReboots = @($SiteFindings | Where-Object { $_.Item -eq 'Host Reboot (Period)' })
    $nicNotes = @($SiteFindings | Where-Object { $_.Item -eq 'NIC Errors/Drops' } | Select-Object -ExpandProperty Notes -Unique)
    $NicErrorsScope = if ($nicNotes.Count -eq 0) { 'n/a' } elseif ($nicNotes -like 'Live value*') { 'live value' } else { 'reporting period' }
    $NicErrorsTotal = (@($SiteFindings | Where-Object { $_.Item -eq 'NIC Errors/Drops' }) | ForEach-Object { [double]$_.Value } | Measure-Object -Sum).Sum

    # Storage / datastores - grouped by Object (datastore name) so a datastore shared across two
    # clusters in the same site is only counted/listed once, not once per cluster it's mounted to.
    $dsGroups = $SiteFindings | Where-Object { $_.Area -eq 'Storage' -and $_.Item -eq 'Datastore' } | Group-Object Object
    $DatastoresRaw = foreach ($g in $dsGroups) {
        $f = $g.Group | Select-Object -First 1
        $p = $f.Value -split '\|'
        $capGB = [double]$p[0]; $freeGB = [double]$p[1]
        $usedPct = if ($capGB -gt 0) { (($capGB - $freeGB) / $capGB) * 100 } else { 0 }
        $pf = $SiteFindings | Where-Object { $_.Item -eq 'Datastore Period' -and $_.Object -eq $f.Object } | Select-Object -First 1
        $pp = if ($pf) { $pf.Value -split '\|' } else { @('','') }
        $peakPct = if ($pp[0]) { [double]$pp[0] } else { $null }
        [pscustomobject]@{ Name = $f.Object; CapacityGB = $capGB; FreeGB = $freeGB; UsedPct = $usedPct; PeakPct = $peakPct; Status = $f.Status }
    }
    $Datastores = @($DatastoresRaw | Sort-Object Name)
    $dsCapTotal  = [double](($Datastores | Measure-Object -Property CapacityGB -Sum).Sum)
    $dsFreeTotal = [double](($Datastores | Measure-Object -Property FreeGB -Sum).Sum)
    $dsUsagePct = if ($dsCapTotal -gt 0) { (($dsCapTotal - $dsFreeTotal) / $dsCapTotal) * 100 } else { $null }
    $dsInaccessible = [bool]($Datastores | Where-Object { $_.Status -eq 'Critical' })

    $VsanEnabledAny = [bool]($SiteFindings | Where-Object { $_.Item -eq 'vSAN Enabled' })
    $StorageLabelParts = @()
    if ($Datastores.Count -gt 0) { $StorageLabelParts += 'VMFS on SAN' }
    if ($VsanEnabledAny) { $StorageLabelParts += 'vSAN' }
    $StorageLabel = if ($StorageLabelParts.Count -gt 0) { ($StorageLabelParts | Select-Object -Unique) -join ' + ' } else { 'n/a' }

    # Networking - same uplink/VLAN-0 exclusion used throughout this script.
    $PgFindings  = $SiteFindings | Where-Object { $_.Item -eq 'Port Group' }
    $VdsFindings = $SiteFindings | Where-Object { $_.Item -eq 'vDS' }
    $VdsCountVal = @($VdsFindings | Select-Object -ExpandProperty Object -Unique).Count
    $VlanCountVal = @($PgFindings | Where-Object {
        $parts = $_.Value -split '\|'
        $parts[2] -eq 'True' -and $parts[0] -ne '0'
    } | ForEach-Object { ($_.Value -split '\|')[0] } | Select-Object -Unique).Count

    $TeamingValues = @($PgFindings | ForEach-Object { ($_.Value -split '\|')[1] } | Where-Object { $_ } | Select-Object -Unique)
    $NicTeamingPolicy = if ($TeamingValues.Count -gt 0) { $TeamingValues -join ', ' } else { 'n/a' }

    $MtuValues = @($VdsFindings | Select-Object -ExpandProperty Value -Unique)
    $MtuConsistent = $MtuValues.Count -le 1
    $MtuText = if ($MtuValues.Count -eq 1) { "Consistent ($($MtuValues[0]))" }
               elseif ($MtuValues.Count -gt 1) { "Mismatch: $($MtuValues -join ' vs ')" }
               else { 'n/a' }

    $nicRedundancy = @($SiteFindings | Where-Object { $_.Item -eq 'Physical NIC Redundancy' })
    $nicBad = @($nicRedundancy | Where-Object { $_.Status -ne 'Healthy' })
    $NicRedundancyOk = $nicRedundancy.Count -gt 0 -and $nicBad.Count -eq 0
    $NicRedundancyText = if ($nicRedundancy.Count -eq 0) { 'n/a' }
                         elseif ($NicRedundancyOk) { 'Yes, all hosts' }
                         else { "No - $($nicBad.Count) host(s) lacking redundancy" }

    $netStatuses = @($nicRedundancy | Select-Object -ExpandProperty Status) +
                   @($SiteFindings | Where-Object { $_.Item -eq 'NIC Errors/Drops' } | Select-Object -ExpandProperty Status) +
                   @($(if ($MtuConsistent) { 'Healthy' } else { 'Warning' }))
    $NetworkStatus = if ($netStatuses.Count -gt 0) { Get-WorstStatus $netStatuses } else { 'Unable to Check' }

    # Security & compliance - per-host findings rolled up to one site-wide status + short display
    # text per item, in the same spirit as the old report's bullets but sized for a dashboard tile.
    $secureBootRows = @($SiteFindings | Where-Object { $_.Item -eq 'Secure Boot' })
    $localAcctRows  = @($SiteFindings | Where-Object { $_.Item -eq 'Local Accounts' })
    $syslogRows     = @($SiteFindings | Where-Object { $_.Item -eq 'Syslog' })
    $logDirRows     = @($SiteFindings | Where-Object { $_.Item -eq 'Syslog Log Directory' })

    $sbWorst = if ($secureBootRows.Count -gt 0) { Get-WorstStatus ($secureBootRows | Select-Object -ExpandProperty Status) } else { 'Unable to Check' }
    $sbBad   = @($secureBootRows | Where-Object { $_.Status -ne 'Healthy' }).Count
    $sbText  = if ($secureBootRows.Count -eq 0) { 'n/a' } elseif ($sbWorst -eq 'Healthy') { 'Enabled' } else { "Disabled on $sbBad host(s)" }

    $acctWorst = if ($localAcctRows.Count -gt 0) { Get-WorstStatus ($localAcctRows | Select-Object -ExpandProperty Status) } else { 'Unable to Check' }
    $acctBad   = @($localAcctRows | Where-Object { $_.Status -ne 'Healthy' }).Count
    $acctText  = if ($localAcctRows.Count -eq 0) { 'n/a' } elseif ($acctWorst -eq 'Healthy') { 'Compliant' } else { "$acctBad host(s) with unexpected accounts" }

    $syslogWorst = if ($syslogRows.Count -gt 0) { Get-WorstStatus ($syslogRows | Select-Object -ExpandProperty Status) } else { 'Unable to Check' }
    $syslogBad   = @($syslogRows | Where-Object { $_.Status -ne 'Healthy' }).Count
    $syslogText  = if ($syslogRows.Count -eq 0) { 'n/a' } elseif ($syslogWorst -eq 'Healthy') { 'Configured on all hosts' } else { "Not configured on $syslogBad host(s)" }

    $logDirWorst = if ($logDirRows.Count -gt 0) { Get-WorstStatus ($logDirRows | Select-Object -ExpandProperty Status) } else { 'Unable to Check' }
    $logDirBad   = @($logDirRows | Where-Object { $_.Status -ne 'Healthy' }).Count
    $logDirText  = if ($logDirRows.Count -eq 0) { 'n/a' } elseif ($logDirWorst -eq 'Healthy') { 'Configured on all hosts' } else { "Not configured on $logDirBad host(s)" }

    $SecurityStatus = Get-WorstStatus @($sbWorst, $acctWorst, $syslogWorst, $logDirWorst)

    # Backup & DR - whether -BackupInfo was supplied for this site; the detail itself (appliance,
    # schedule, retention, status) comes straight from that parameter, never fabricated. A
    # Warning/Critical backup status counts toward this site's risk totals and Action Plan just
    # like any other finding - a failed/expired backup solution is exactly the kind of thing that
    # belongs in "risk issues", not a fact hidden away in its own panel.
    $backupSupplied = $BackupInfo.ContainsKey($SiteLabel)
    $backupDetail = if ($backupSupplied) { $BackupInfo[$SiteLabel] } else { $null }
    $backupStatus = if ($backupDetail -and $backupDetail.Status) { $backupDetail.Status } else { 'Manual/External Required' }
    if ($backupStatus -eq 'Critical') {
        $CritCount++
        $OverallHealth = 'Critical'
    } elseif ($backupStatus -eq 'Warning' -and $OverallHealth -ne 'Critical') {
        $WarnCount++
        $OverallHealth = 'Warning'
    }

    # Action plan - every Warning/Critical finding for this site, Critical first, with the backup
    # issue (if any) surfaced first since it's typically the most business-impacting item.
    # Appliance and Hardware findings can never appear here since those checks are no longer
    # collected at all.
    $ActionItems = @($SiteFindings | Where-Object { $_.Status -in 'Critical','Warning' } |
        Sort-Object @{Expression = { if ($_.Status -eq 'Critical') { 0 } else { 1 } }} |
        ForEach-Object {
            $planOverride = Get-ActionPlanOverride -Site $SiteLabel -Object $_.Object -Issue $_.Item
            [pscustomobject]@{
                Severity   = if ($_.Status -eq 'Critical') { 'High' } else { 'Medium' }
                Area       = $_.Area
                Object     = $_.Object
                Cluster    = $_.Cluster
                Item       = $_.Item
                Value      = Get-ActionItemDisplayValue -Item $_.Item -Value $_.Value
                Notes      = $_.Notes
                ActionPlan = $(if ($planOverride) { $planOverride.ActionPlan } else { '' })
                PlanStatus = $(if ($planOverride) { $planOverride.Status } else { '' })
            }
        })
    if ($backupStatus -in 'Critical','Warning') {
        $backupPlanOverride = Get-ActionPlanOverride -Site $SiteLabel -Object $SiteLabel -Issue 'Backup & Disaster Recovery'
        $ActionItems = @([pscustomobject]@{
            Severity   = if ($backupStatus -eq 'Critical') { 'High' } else { 'Medium' }
            Area       = 'Backup & DR'
            Object     = $SiteLabel
            Cluster    = ''
            Item       = 'Backup & Disaster Recovery'
            Value      = "$($backupDetail.Appliance) - Status: $backupStatus"
            Notes      = $backupDetail.Notes
            ActionPlan = $(if ($backupPlanOverride) { $backupPlanOverride.ActionPlan } else { '' })
            PlanStatus = $(if ($backupPlanOverride) { $backupPlanOverride.Status } else { '' })
        }) + $ActionItems
    }

    # Per-cluster breakdown for this site's own dashboard page.
    $clusterRows = @(foreach ($cn in $ClusterNames) {
        $hf = $AllHostFindings | Where-Object { $_.Cluster -eq $cn } | Select-Object -First 1
        $clusterHosts = if ($hf) { [int]($hf.Value -split '\|')[0] } else { 0 }
        $clusterVMs = 0
        foreach ($g in ($SiteFindings | Where-Object { $_.Area -eq 'VM' -and $_.Item -eq 'Guest OS' -and $_.Cluster -eq $cn })) { $clusterVMs += [int]$g.Value }
        $cCpuF = $capFindings | Where-Object { $_.Item -eq 'CPU' -and $_.Cluster -eq $cn } | Select-Object -First 1
        $cMemF = $capFindings | Where-Object { $_.Item -eq 'Memory' -and $_.Cluster -eq $cn } | Select-Object -First 1
        $cCpuPct = if ($cCpuF) { $p = $cCpuF.Value -split '\|'; if ($p[1] -and $p[1] -ne '') { [double]$p[1] } else { $null } } else { $null }
        $cMemPct = if ($cMemF) { $p = $cMemF.Value -split '\|'; if ($p[1] -and $p[1] -ne '') { [double]$p[1] } else { $null } } else { $null }
        [pscustomobject]@{ Cluster = $cn; Hosts = $clusterHosts; VMs = $clusterVMs; CpuPct = $cCpuPct; MemPct = $cMemPct }
    })

    # VM OS distribution, most common guest OS first.
    $osGroups = $SiteFindings | Where-Object { $_.Area -eq 'VM' -and $_.Item -eq 'Guest OS' } | Group-Object Object
    $OsDistribution = @($osGroups | ForEach-Object {
        [pscustomobject]@{ Name = $_.Name; Count = ($_.Group | Measure-Object -Property Value -Sum).Sum }
    } | Sort-Object Count -Descending)

    $SummaryText = if ($CritCount -gt 0) {
        "The VMware environment consisting of 1 vCenter Server and $HostCountTotal ESXi hosts has $CritCount critical issue(s) identified during this health check that require prompt attention."
    } else {
        "The VMware environment consisting of 1 vCenter Server and $HostCountTotal ESXi hosts is in a healthy, stable, and fully supported state. No Critical issues were identified during this health check. The platform operates efficiently and is ready to support current and future workloads."
    }

    [pscustomobject]@{
        Site              = $SiteLabel
        VCenterVersion    = $VCenterVersionText
        OverallHealth     = $OverallHealth
        HighRisk          = $CritCount
        MediumRisk        = $WarnCount
        LowRisk           = $UnableCount
        HostCount         = $HostCountTotal
        VmCount           = $VmCountTotal
        ClusterCount      = $ClusterCount
        ClusterRows       = $clusterRows
        EsxiVersion       = $(if ($EsxiVersionDisplay) { $EsxiVersionDisplay } else { 'n/a' })
        StorageLabel      = $StorageLabel
        DrsOn             = $drsOn
        HaOn              = $haOn
        CpuPct            = $cpuUsagePct
        CpuStatus         = $(if ($cpuUsagePct -ne $null) { Get-PctStatus $cpuUsagePct } else { 'Unable to Check' })
        CpuCapGHz         = $cpuCapTotal / 1000
        CpuUsedGHz        = $cpuUsedTotal / 1000
        CpuFreeGHz        = ($cpuCapTotal - $cpuUsedTotal) / 1000
        MemPct            = $memUsagePct
        MemStatus         = $(if ($memUsagePct -ne $null) { Get-PctStatus $memUsagePct } else { 'Unable to Check' })
        MemCapGB          = $memCapTotal / 1024
        MemUsedGB         = $memUsedTotal / 1024
        MemFreeGB         = ($memCapTotal - $memUsedTotal) / 1024
        StoragePct        = $dsUsagePct
        StorageStatus     = $(if ($dsInaccessible) { 'Critical' } elseif ($dsUsagePct -ne $null) { Get-PctStatus $dsUsagePct } else { 'Unable to Check' })
        StorageCapGB      = $dsCapTotal
        StorageUsedGB     = $dsCapTotal - $dsFreeTotal
        StorageFreeGB     = $dsFreeTotal
        Datastores        = $Datastores
        VdsCount          = $VdsCountVal
        VlanCount         = $VlanCountVal
        NicTeamingPolicy  = $NicTeamingPolicy
        MtuConsistent     = $MtuConsistent
        MtuText           = $MtuText
        NicRedundancyOk   = $NicRedundancyOk
        NicRedundancyText = $NicRedundancyText
        NetworkStatus     = $NetworkStatus
        SecureBootStatus  = $sbWorst
        SecureBootText    = $sbText
        LocalAcctStatus   = $acctWorst
        LocalAcctText     = $acctText
        SyslogStatus      = $syslogWorst
        SyslogText        = $syslogText
        LogDirStatus      = $logDirWorst
        LogDirText        = $logDirText
        SecurityStatus    = $SecurityStatus
        BackupSupplied    = $backupSupplied
        BackupDetail      = $backupDetail
        ActionItems       = $ActionItems
        OsDistribution    = $OsDistribution
        SummaryText       = $SummaryText
        CpuPeakPct        = $cpuPeakPct
        MemPeakPct        = $memPeakPct
        PeriodEventsCollected = $PeriodEventsCollected
        PeriodAlarms      = $PeriodAlarms
        AlarmsCritical    = & $periodCount 'Period: Alarms Critical'
        AlarmsWarning     = & $periodCount 'Period: Alarms Warning'
        HostOutages       = & $periodCount 'Period: Host Outages'
        HostShutdowns     = & $periodCount 'Period: Host Shutdowns'
        HaRestarts        = & $periodCount 'Period: HA Restarts'
        VMotions          = & $periodCount 'Period: vMotions'
        VmsAdded          = & $periodCount 'Period: VMs Added'
        VmsRemoved        = & $periodCount 'Period: VMs Removed'
        FailedLogins      = & $periodCount 'Period: Failed Logins'
        HostReboots       = $HostReboots
        RetentionNote     = $(if ($retentionF) { $retentionF.Value } else { $null })
        NicErrorsTotal    = $NicErrorsTotal
        NicErrorsScope    = $NicErrorsScope
    }
}

# Writes the combined multi-site HTML dashboard - one static, self-contained file with no
# external dependencies (no CDN/internet access assumed), so it opens correctly straight from disk
# on an offline/internal machine. This is the ONLY report artifact the script produces now.
function ConvertTo-Slug {
    param([string]$Text)
    $slug = ($Text -replace '[^a-zA-Z0-9]+', '-').Trim('-').ToLower()
    if (-not $slug) { return 'site' }
    return $slug
}

function Write-DashboardHtml {
    param([object[]]$Summaries, [string]$OutputPath, [string]$RunDateDisplay, [string]$ScriptBuild)

    $summaries = @($Summaries)
    if ($summaries.Count -eq 0) { return }

    $healthColor = @{ Healthy = '#2e7d32'; Warning = '#e6a100'; Critical = '#c62828' }
    $healthLabelText = @{ Healthy = 'Healthy - No Issues Detected'; Warning = 'Healthy - Minor Issues Detected'; Critical = 'Attention Required - Critical Issues' }
    # "Healthy Sites" counts every site that isn't Critical - a site with only Warning-level
    # findings still shows its own badge as "Healthy - Minor Issues Detected", so it belongs here
    # too, not just the (in practice almost never reached) zero-findings case. "Sites with
    # Warnings" is a narrower, informational subset of that same count - how many of the healthy
    # sites still have at least one Warning worth a look.
    $healthCounts = @{
        Healthy  = @($summaries | Where-Object { $_.OverallHealth -ne 'Critical' }).Count
        Warning  = @($summaries | Where-Object { $_.OverallHealth -eq 'Warning' }).Count
        Critical = @($summaries | Where-Object { $_.OverallHealth -eq 'Critical' }).Count
    }
    $totalHigh   = ($summaries | Measure-Object -Property HighRisk -Sum).Sum
    $totalMedium = ($summaries | Measure-Object -Property MediumRisk -Sum).Sum
    $totalHosts  = ($summaries | Measure-Object -Property HostCount -Sum).Sum
    $totalVMs    = ($summaries | Measure-Object -Property VmCount -Sum).Sum

    # Distinct dark, solid color per site, cycling through this palette by position - never the
    # green/amber/red health colors, which already mean something specific elsewhere (risk badges,
    # KPI tiles). The Overview tab keeps its own fixed navy.
    $tabPalette = @('#1E40AF','#0F766E','#4338CA','#7F1D1D','#374151','#9A3412','#86198F','#3730A3')

    # Fixed decorative palette for the 5 non-status tiles on every site page (ESXi Hosts, Clusters,
    # VMs, ESXi Version, Storage Type), plus dedicated colors for the DRS/HA status tiles - all 7
    # distinct on every single page, never white, never a duplicate within the same page.
    $tileBlue = '#1565C0'; $tilePurple = '#6A1B9A'; $tileTeal = '#00897B'; $tileIndigo = '#283593'; $tileBrown = '#6D4C41'
    $tileDrs = '#37474F'; $tileHa = '#880E4F'

    function Get-PctBarColor {
        param([Nullable[double]]$Pct)
        if ($Pct -eq $null) { return '#888' }
        switch (Get-PctStatus $Pct) {
            'Critical' { '#c62828' }
            'Warning'  { '#e6a100' }
            default    { '#2e7d32' }
        }
    }

    function Get-BarHtml {
        param([Nullable[double]]$Pct, [string]$Status, [string]$Label, [string]$ValueText, [string]$DetailHtml = '')
        $pctColorLocal = @{ Healthy = '#2e7d32'; Warning = '#e6a100'; Critical = '#c62828'; 'Unable to Check' = '#888' }
        $color = $pctColorLocal[$Status]
        $width = if ($Pct -ne $null) { [Math]::Min(100, [Math]::Max(0, $Pct)) } else { 0 }
@"
        <div class="bar-row">
          <div class="bar-label"><span>$(ConvertTo-HtmlSafe $Label)</span><span style="color:$color; font-weight:bold">$(ConvertTo-HtmlSafe $ValueText)</span></div>
          <div class="bar-track"><div class="bar-fill" style="width:$width%;background:$color"></div></div>
          $DetailHtml
        </div>
"@
    }

    function Get-StatusPillHtml {
        param([string]$Status, [string]$Text)
        $variant = switch ($Status) {
            'Healthy' { 'ok' }
            'Warning' { 'warn' }
            'Critical' { 'bad' }
            default { 'info' }
        }
        "<span class=`"status-pill $variant`"><span class=`"dot`"></span>$(ConvertTo-HtmlSafe $Text)</span>"
    }

    function Get-MiniStatVariant {
        param([string]$Status)
        switch ($Status) {
            'Healthy' { 'ok' }
            'Warning' { 'warn' }
            'Critical' { 'bad' }
            default { '' }
        }
    }

    # --- Overview page: KPI stat row + one card per site --------------------------------------
    $overviewCards = ($summaries | ForEach-Object {
        $s = $_
        $slug = ConvertTo-Slug $s.Site
        $cpuText = if ($s.CpuPct -ne $null) { "{0:N1}%" -f $s.CpuPct } else { 'n/a' }
        $memText = if ($s.MemPct -ne $null) { "{0:N1}%" -f $s.MemPct } else { 'n/a' }
        $stgText = if ($s.StoragePct -ne $null) { "{0:N1}%" -f $s.StoragePct } else { 'n/a' }
        $color = $healthColor[$s.OverallHealth]
        $complianceText = if ($s.SecurityStatus -eq 'Healthy') { 'Compliant' } elseif ($s.SecurityStatus -in 'Unable to Check','Manual/External Required') { 'n/a' } else { 'Non-Compliant' }
        $ovOutages = if ($s.HostOutages -gt 0) { '<span style="color:#c62828">' + $s.HostOutages + '</span>' } else { '0' }
        $ovPeriodText = if ($s.PeriodEventsCollected) { "$($s.AlarmsCritical + $s.AlarmsWarning) / $ovOutages" } else { 'n/a' }
        $complianceColor = if ($s.SecurityStatus -eq 'Healthy') { '#2e7d32' } elseif ($s.SecurityStatus -in 'Unable to Check','Manual/External Required') { '#888' } else { '#c62828' }
@"
      <div class="ov-card" onclick="showPage('$slug')" style="border-top-color:$color" data-site="$(ConvertTo-HtmlSafe $s.Site)" data-status="$($s.OverallHealth)" data-issues="$(if (($s.HighRisk + $s.MediumRisk) -gt 0) { 'yes' } else { 'no' })">
        <div class="ov-head"><h2>$(ConvertTo-HtmlSafe $s.Site)</h2><span class="badge" style="background:$color">$(ConvertTo-HtmlSafe $healthLabelText[$s.OverallHealth])</span></div>
        <div class="risk-row"><span class="risk risk-high">High: $($s.HighRisk)</span><span class="risk risk-med">Medium: $($s.MediumRisk)</span><span class="risk risk-low">Low: $($s.LowRisk)</span></div>
        <table class="metrics">
          <tr><td>ESXi Hosts / Clusters / VMs</td><td>$($s.HostCount) / $($s.ClusterCount) / $($s.VmCount)</td></tr>
          <tr><td>vCenter / ESXi Version</td><td>$(ConvertTo-HtmlSafe $s.VCenterVersion) / $(ConvertTo-HtmlSafe $s.EsxiVersion)</td></tr>
          <tr><td>Storage Type</td><td>$(ConvertTo-HtmlSafe $s.StorageLabel)</td></tr>
          <tr><td>vSphere DRS / HA</td><td>$(if ($s.DrsOn) {'ON'} else {'<span style="color:#c62828">OFF</span>'}) / $(if ($s.HaOn) {'ON'} else {'<span style="color:#c62828">OFF</span>'})</td></tr>
          <tr><td>CPU / Mem / Storage</td><td>$cpuText / $memText / $stgText</td></tr>
          <tr><td>Backup Configured</td><td>$(if ($s.BackupSupplied -and -not ($s.BackupDetail.Hidden -eq $true)) {'Yes'} else {'No'})</td></tr>
          <tr><td>Compliance</td><td style="color:$complianceColor">$complianceText</td></tr>
          <tr><td>Alarms / Host Outages (Period)</td><td>$ovPeriodText</td></tr>
        </table>
        <span class="ov-link">View Full Details &rarr;</span>
      </div>
"@
    }) -join "`n"

    # --- Tab navigation bar (circular, full site name inside each circle) ---
    $tabButtons = (@('<button class="tab overview-tab active" id="tab-overview" onclick="showPage(''overview'')"><span class="tab-circle">Overview</span></button>') + ($summaries | ForEach-Object {
        $i = $summaries.IndexOf($_)
        $slug = ConvertTo-Slug $_.Site
        $tabColor = $tabPalette[$i % $tabPalette.Count]
        "<button class=`"tab`" id=`"tab-$slug`" onclick=`"showPage('$slug')`"><span class=`"tab-circle`" style=`"background:$tabColor`">$(ConvertTo-HtmlSafe $_.Site)</span></button>"
    })) -join "`n    "

    # --- One full, panel-rich page per site ---
    $sitePages = ($summaries | ForEach-Object {
        $s = $_
        $slug = ConvertTo-Slug $s.Site
        $color = $healthColor[$s.OverallHealth]

        $clusterTableRows = if ($s.ClusterRows.Count -gt 0) {
            ($s.ClusterRows | ForEach-Object {
                $cr = $_
                $crCpuVal = if ($cr.CpuPct -ne $null) { $cr.CpuPct } else { 0 }
                $crMemVal = if ($cr.MemPct -ne $null) { $cr.MemPct } else { 0 }
                $crCpuText = if ($cr.CpuPct -ne $null) { "{0:N1}%" -f $cr.CpuPct } else { 'n/a' }
                $crMemText = if ($cr.MemPct -ne $null) { "{0:N1}%" -f $cr.MemPct } else { 'n/a' }
@"
          <tr><td>$(ConvertTo-HtmlSafe $cr.Cluster)</td><td>$($cr.Hosts)</td><td>$($cr.VMs)</td>
            <td><div class="mini-bar-wrap"><div class="mini-bar-track"><div class="mini-bar-fill" style="width:$crCpuVal%;background:$(Get-PctBarColor $cr.CpuPct)"></div></div><span>$crCpuText</span></div></td>
            <td><div class="mini-bar-wrap"><div class="mini-bar-track"><div class="mini-bar-fill" style="width:$crMemVal%;background:$(Get-PctBarColor $cr.MemPct)"></div></div><span>$crMemText</span></div></td>
          </tr>
"@
            }) -join "`n"
        } else { "<tr><td colspan='5' style='color:#999'>No cluster detail available</td></tr>" }

        $dsRows = if ($s.Datastores.Count -gt 0) {
            ($s.Datastores | ForEach-Object {
                $ds = $_
                $peakCell = if ($ds.PeakPct -ne $null) {
                    "<div class=`"mini-bar-wrap`"><div class=`"mini-bar-track`"><div class=`"mini-bar-fill`" style=`"width:$([Math]::Min(100, $ds.PeakPct))%;background:$(Get-PctBarColor $ds.PeakPct)`"></div></div><span>$("{0:N1}" -f $ds.PeakPct)%</span></div>"
                } else { "<span style=`"color:#999`">n/a</span>" }
@"
              <tr><td>$(ConvertTo-HtmlSafe $ds.Name)</td><td>$("{0:N0}" -f $ds.CapacityGB) GB</td><td>$("{0:N2}" -f $ds.FreeGB) GB</td>
                <td><div class="mini-bar-wrap"><div class="mini-bar-track"><div class="mini-bar-fill" style="width:$($ds.UsedPct)%;background:$(Get-PctBarColor $ds.UsedPct)"></div></div><span>$("{0:N1}" -f $ds.UsedPct)%</span></div></td>
                <td>$peakCell</td>
                <td>$(Get-StatusPillHtml -Status $ds.Status -Text $ds.Status)</td></tr>
"@
            }) -join "`n"
        } else { "<tr><td colspan='6' style='color:#999'>No datastores found</td></tr>" }

        $osRows = if ($s.OsDistribution.Count -gt 0) {
            $maxCount = ($s.OsDistribution | Select-Object -First 1).Count
            ($s.OsDistribution | ForEach-Object {
                $pctWidth = if ($maxCount -gt 0) { [Math]::Max(3, ($_.Count / $maxCount) * 100) } else { 3 }
                "<div class=`"os-bar-row`"><div class=`"os-name`">$(ConvertTo-HtmlSafe $_.Name)</div><div class=`"os-track`"><div class=`"os-fill`" style=`"width:$pctWidth%`"></div></div><div class=`"os-count`">$($_.Count)</div></div>"
            }) -join "`n"
        } else { "<p style='color:#999'>No VM inventory found</p>" }

        $actionRows = if ($s.ActionItems.Count -gt 0) {
            ($s.ActionItems | ForEach-Object {
                $sevClass = if ($_.Severity -eq 'High') { 'high' } else { 'med' }
@"
          <div class="action-card $sevClass">
            <div class="ac-head"><span class="sev-badge $sevClass">$($_.Severity)</span>$(if ($_.PlanStatus) { " <span class=`"plan-status-badge`">$(ConvertTo-HtmlSafe $_.PlanStatus)</span>" })</div>
            <div class="ac-title">$(ConvertTo-HtmlSafe $_.Item): $(ConvertTo-HtmlSafe $_.Value)</div>
            <div class="ac-sub">$(ConvertTo-HtmlSafe $_.Object)$(if ($_.Cluster) { " &middot; $(ConvertTo-HtmlSafe $_.Cluster)" })</div>
$(if ($_.Notes) { "            <div class=`"ac-notes`">$(ConvertTo-HtmlSafe $_.Notes)</div>" })
$(if ($_.ActionPlan) { "            <div class=`"ac-plan`"><strong>Action Plan:</strong> $(ConvertTo-HtmlSafe $_.ActionPlan)</div>" })
          </div>
"@
            }) -join "`n"
        } else { $null }

        $actionPlanBody = if ($actionRows) {
            "<div class=`"action-grid`">`n$actionRows`n</div>"
        } else {
@"
      <div class="center-callout">
        $(Get-StatusPillHtml -Status 'Healthy' -Text 'No Warning or Critical items flagged for this site')
      </div>
"@
        }

        $backupBody = if ($s.BackupSupplied -and $s.BackupDetail.Status -in 'Healthy','Warning','Critical') {
            $bi = $s.BackupDetail
            $biStatus = $bi.Status
            $statusText = switch ($biStatus) {
                'Healthy'  { 'Successfully Completed' }
                'Critical' { if ($bi.Notes) { $bi.Notes } else { 'Failed' } }
                'Warning'  { if ($bi.Notes) { $bi.Notes } else { 'Attention Required' } }
            }
            $flagClass = switch ($biStatus) { 'Critical' { 'critical' }; 'Warning' { 'warn' }; default { 'healthy' } }
@"
      <table class="metrics">
        <tr><td>Appliance</td><td>$(ConvertTo-HtmlSafe $bi.Appliance) ($(ConvertTo-HtmlSafe $biStatus))</td></tr>
        <tr><td>Schedule</td><td>$(ConvertTo-HtmlSafe $bi.Schedule)</td></tr>
        <tr><td>Retention</td><td style="white-space:nowrap">$(ConvertTo-HtmlSafe $bi.Retention)</td></tr>
        <tr><td>Status</td><td>$(ConvertTo-HtmlSafe $statusText)</td></tr>
      </table>
      <div class="backup-flag $flagClass">$(ConvertTo-HtmlSafe $biStatus)</div>
"@
        } elseif ($s.BackupSupplied) {
            # Explicitly supplied but with a known reason it's not yet tracked as Healthy/Warning/
            # Critical (e.g. a newly handed-over site whose backup management isn't ours yet) -
            # distinct from "no data supplied at all" below, since there IS a specific reason to show.
            $bi = $s.BackupDetail
            # -BackupInfo can set 'Label' (short, shown as the whole pill - no separate reason line
            # below it) instead of/alongside 'Notes' (always shown as a longer reason paragraph
            # under the generic 'Manual/External Required' pill) when a one-line reason is all
            # that's wanted.
            $reasonText = if ($bi.Notes) { $bi.Notes } else { 'Manual/External Required' }
            $pillText = if ($bi.Label) { $bi.Label } else { 'Manual/External Required' }
@"
      <div class="center-callout">
        $(Get-StatusPillHtml -Status 'Manual/External Required' -Text $pillText)
$(if (-not $bi.Label) { "        <p style=`"color:#999;font-size:13px;margin:12px 0 0`">$(ConvertTo-HtmlSafe $reasonText)</p>" })
      </div>
      <div class="backup-flag warn">Pending</div>
"@
        } else {
@"
      <div class="center-callout">
        $(Get-StatusPillHtml -Status 'Manual/External Required' -Text 'Manual/External Required')
        <p style="color:#999;font-size:13px;margin:12px 0 0">Not supplied for this run - pass -BackupInfo to include backup device/solution status here.</p>
      </div>
"@
        }

        # -BackupInfo can set 'Hidden' to drop the Backup & Disaster Recovery panel from this
        # site's page entirely (e.g. a site where backup tracking doesn't apply at all), rather
        # than showing a pill/reason for it.
        $backupPanelHidden = $s.BackupSupplied -and ($s.BackupDetail.Hidden -eq $true)
        $backupPanelHtml = if ($backupPanelHidden) { '' } else {
@"
          <div class="panel" style="border-top-color:#6D4C41">
            <h3><span class="n" style="background:#6D4C41">&#9729;&#65039;</span>Backup &amp; Disaster Recovery</h3>
$backupBody
          </div>
"@
        }

        $mtuVariant = if ($s.MtuConsistent) { 'ok' } else { 'warn' }
        $mtuIcon = if ($s.MtuConsistent) { [char]0x2705 } else { [char]0x26A0 }
        $redundancyVariant = if ($s.NicRedundancyOk) { 'ok' } else { 'bad' }

        $cpuValueText = if ($s.CpuPct -ne $null) { "{0:N1}%" -f $s.CpuPct } else { 'n/a' }
        $memValueText = if ($s.MemPct -ne $null) { "{0:N1}%" -f $s.MemPct } else { 'n/a' }
        $stgValueText = if ($s.StoragePct -ne $null) { "{0:N1}%" -f $s.StoragePct } else { 'n/a' }
        $cpuDetail = "<div class=`"cap-detail`"><span><b>$("{0:N2}" -f $s.CpuCapGHz)</b> GHz total</span><span><b>$("{0:N2}" -f $s.CpuUsedGHz)</b> GHz used</span><span><b>$("{0:N2}" -f $s.CpuFreeGHz)</b> GHz free</span>$(if ($s.CpuPeakPct -ne $null) { "<span><b>$("{0:N1}" -f $s.CpuPeakPct)%</b> peak</span>" })</div>"
        $memDetail = "<div class=`"cap-detail`"><span><b>$("{0:N2}" -f $s.MemCapGB)</b> GB total</span><span><b>$("{0:N2}" -f $s.MemUsedGB)</b> GB used</span><span><b>$("{0:N2}" -f $s.MemFreeGB)</b> GB free</span>$(if ($s.MemPeakPct -ne $null) { "<span><b>$("{0:N1}" -f $s.MemPeakPct)%</b> peak</span>" })</div>"
        # --- Events & changes during the reporting period (vCenter event log) ---
        $periodBody = if ($s.PeriodEventsCollected) {
            $pStat = {
                param($Val, [string]$Icon, [string]$Label, [string]$BadVariant = '')
                $variant = if ($BadVariant -and $Val -gt 0) { $BadVariant } elseif ($BadVariant) { 'ok' } else { '' }
                "<div class=`"mini-stat $variant`"><span class=`"mi-icon`">$Icon</span><span class=`"mi-val`">$Val</span><span class=`"mi-label`">$Label</span></div>"
            }
            $alarmRows = if ($s.PeriodAlarms.Count -gt 0) {
                ($s.PeriodAlarms | Select-Object -First 25 | ForEach-Object {
                    $sev = if ($_.Red -gt 0) { Get-StatusPillHtml -Status 'Critical' -Text 'Critical' } else { Get-StatusPillHtml -Status 'Warning' -Text 'Warning' }
                    "              <tr><td>$(ConvertTo-HtmlSafe $_.Alarm)</td><td>$(ConvertTo-HtmlSafe $_.Object)</td><td>$($_.Count)</td><td>$(ConvertTo-HtmlSafe $_.Last)</td><td>$sev</td></tr>"
                }) -join "`n"
            } else { "<tr><td colspan='5' style='color:#999'>No alarms triggered during the reporting period</td></tr>" }
            $rebootText = if ($s.HostReboots.Count -gt 0) {
                "<p style=`"color:#777;font-size:13px;margin:10px 0 0`"><b>Hosts rebooted:</b> $((($s.HostReboots | ForEach-Object { "$(ConvertTo-HtmlSafe $_.Object) ($(ConvertTo-HtmlSafe $_.Value))" }) -join ', '))</p>"
            } else { '' }
            $retentionText = if ($s.RetentionNote) {
                "<p style=`"color:#8a6100;font-size:13px;margin:10px 0 0`">&#9888;&#65039; $(ConvertTo-HtmlSafe $s.RetentionNote) - counts below may be incomplete.</p>"
            } else { '' }
@"
            <div class="mini-grid">
              $(& $pStat $s.AlarmsCritical '&#128680;' 'Critical Alarms Triggered' 'bad')
              $(& $pStat $s.AlarmsWarning '&#9888;&#65039;' 'Warning Alarms Triggered' 'warn')
              $(& $pStat $s.HostOutages '&#128268;' 'Host Connection Lost' 'bad')
              $(& $pStat $s.HaRestarts '&#128260;' 'HA VM Restarts' 'warn')
              $(& $pStat $s.HostReboots.Count '&#9211;&#65039;' 'Host Reboots' 'warn')
              $(& $pStat $s.VMotions '&#10145;&#65039;' 'vMotions (DRS + Manual)')
              $(& $pStat $s.VmsAdded '&#10133;' 'VMs Added')
              $(& $pStat $s.VmsRemoved '&#10134;' 'VMs Removed')
              $(& $pStat $s.FailedLogins '&#128273;' 'Failed Logins' 'warn')
            </div>
            $rebootText
            $retentionText
            <div class="scroll-box" style="margin-top:18px">
              <table class="metrics wide">
                <thead><tr><th>Alarm</th><th>Object</th><th>Times Triggered</th><th>Last Triggered</th><th>Severity</th></tr></thead>
                <tbody>
$alarmRows
                </tbody>
              </table>
            </div>
"@
        } else {
@"
      <div class="center-callout">
        $(Get-StatusPillHtml -Status 'Unable to Check' -Text 'Unable to Check')
        <p style="color:#999;font-size:13px;margin:12px 0 0">The vCenter event log could not be read for this site - see the run log for details.</p>
      </div>
"@
        }

        $stgDetail = "<div class=`"cap-detail`"><span><b>$("{0:N1}" -f $s.StorageCapGB)</b> GB total</span><span><b>$("{0:N2}" -f $s.StorageUsedGB)</b> GB used</span><span><b>$("{0:N2}" -f $s.StorageFreeGB)</b> GB free</span></div>"

@"
      <section class="page" id="page-$slug">
        <div class="site-hero" style="border-left-color:$color">
          <h1>$(ConvertTo-HtmlSafe $s.Site)</h1>
          <span class="badge big" style="background:$color">$(ConvertTo-HtmlSafe $healthLabelText[$s.OverallHealth])</span>
          <div class="meta">$(ConvertTo-HtmlSafe $s.VCenterVersion) &middot; Reporting period $(ConvertTo-HtmlSafe $PeriodDisplay) &middot; Report generated $(ConvertTo-HtmlSafe $RunDateDisplay)</div>
        </div>

        <div class="risk-row big">
          <span class="risk risk-high">High Risk: $($s.HighRisk)</span>
          <span class="risk risk-med">Medium Risk: $($s.MediumRisk)</span>
          <span class="risk risk-low">Low Risk: $($s.LowRisk)</span>
        </div>

        <div class="tile-row">
          <div class="tile" style="background:$tileBlue"><span class="num">$($s.HostCount)</span><span class="label">ESXi Hosts</span></div>
          <div class="tile" style="background:$tilePurple"><span class="num">$($s.ClusterCount)</span><span class="label">Clusters</span></div>
          <div class="tile" style="background:$tileTeal"><span class="num">$($s.VmCount)</span><span class="label">Virtual Machines</span></div>
          <div class="tile" style="background:$tileIndigo"><span class="num" style="font-size:16px">$(ConvertTo-HtmlSafe $s.EsxiVersion)</span><span class="label">ESXi Version</span></div>
          <div class="tile" style="background:$tileDrs"><span class="num $(if ($s.DrsOn) {'on'} else {'off'})">$(if ($s.DrsOn) {'ON'} else {'OFF'})</span><span class="label">vSphere DRS</span></div>
          <div class="tile" style="background:$tileHa"><span class="num $(if ($s.HaOn) {'on'} else {'off'})">$(if ($s.HaOn) {'ON'} else {'OFF'})</span><span class="label">vSphere HA</span></div>
          <div class="tile" style="background:$tileBrown"><span class="num" style="font-size:18px">$(ConvertTo-HtmlSafe $s.StorageLabel)</span><span class="label">Storage Type</span></div>
        </div>

        <div class="panel-grid">
          <div class="panel" style="border-top-color:#1565C0">
            <h3><span class="n" style="background:#1565C0">&#9889;</span>Performance &amp; Capacity ($(ConvertTo-HtmlSafe $PeriodDisplay))</h3>
$(Get-BarHtml -Pct $s.CpuPct -Status $s.CpuStatus -Label 'CPU Usage' -ValueText $cpuValueText -DetailHtml $cpuDetail)
$(Get-BarHtml -Pct $s.MemPct -Status $s.MemStatus -Label 'Memory Usage' -ValueText $memValueText -DetailHtml $memDetail)
$(Get-BarHtml -Pct $s.StoragePct -Status $s.StorageStatus -Label 'Storage Usage' -ValueText $stgValueText -DetailHtml $stgDetail)
          </div>

          <div class="panel" style="border-top-color:#6A1B9A">
            <h3><span class="n" style="background:#6A1B9A">&#127760;</span>Networking Health</h3>
            <div class="mini-grid">
              <div class="mini-stat"><span class="mi-icon">&#128256;</span><span class="mi-val">$($s.VdsCount)</span><span class="mi-label">Distributed Switches</span></div>
              <div class="mini-stat"><span class="mi-icon">&#127991;&#65039;</span><span class="mi-val">$($s.VlanCount)</span><span class="mi-label">VLANs Configured</span></div>
              <div class="mini-stat"><span class="mi-icon">&#9878;&#65039;</span><span class="mi-val" style="font-size:13px">$(ConvertTo-HtmlSafe $s.NicTeamingPolicy)</span><span class="mi-label">NIC Teaming Policy</span></div>
              <div class="mini-stat $mtuVariant"><span class="mi-icon">$mtuIcon</span><span class="mi-val" style="font-size:13px">$(ConvertTo-HtmlSafe $s.MtuText)</span><span class="mi-label">MTU Consistency</span></div>
              <div class="mini-stat $redundancyVariant"><span class="mi-icon">&#128268;</span><span class="mi-val" style="font-size:14px">$(ConvertTo-HtmlSafe $s.NicRedundancyText)</span><span class="mi-label">Redundant NICs</span></div>
              <div class="mini-stat $(if ($s.NicErrorsScope -eq 'n/a') { '' } elseif ($s.NicErrorsTotal -gt 0) { 'warn' } else { 'ok' })"><span class="mi-icon">&#128225;</span><span class="mi-val">$(if ($s.NicErrorsScope -eq 'n/a') { 'n/a' } else { "{0:N0}" -f $s.NicErrorsTotal })</span><span class="mi-label">NIC Errors/Drops ($(ConvertTo-HtmlSafe $s.NicErrorsScope))</span></div>
            </div>
          </div>

          <div class="panel panel-full" style="border-top-color:#00897B">
            <h3><span class="n" style="background:#00897B">&#128451;&#65039;</span>Storage / Datastores <span style="font-weight:normal;font-size:14px;color:#999">($($s.Datastores.Count) total)</span></h3>
            <div class="scroll-box">
              <table class="metrics wide">
                <thead><tr><th>Datastore</th><th>Capacity</th><th>Free</th><th>Used % (Now)</th><th>Peak % (Period)</th><th>Status</th></tr></thead>
                <tbody>
$dsRows
                </tbody>
              </table>
            </div>
          </div>

          <div class="panel panel-full" style="border-top-color:#283593">
            <h3><span class="n" style="background:#283593">&#128421;&#65039;</span>VM Inventory - OS Distribution <span style="font-weight:normal;font-size:14px;color:#999">($($s.VmCount) VMs across $($s.OsDistribution.Count) OS types)</span></h3>
            <div class="scroll-box" style="padding:14px 18px">
$osRows
            </div>
          </div>

          <div class="panel panel-full" style="border-top-color:#BF360C">
            <h3><span class="n" style="background:#BF360C">&#128197;</span>Events &amp; Changes During Reporting Period <span style="font-weight:normal;font-size:14px;color:#999">($(ConvertTo-HtmlSafe $PeriodDisplay))</span></h3>
$periodBody
          </div>

          <div class="panel" style="border-top-color:#2e7d32">
            <h3><span class="n" style="background:#2e7d32">&#128737;&#65039;</span>Security &amp; Compliance</h3>
            <div class="mini-grid">
              <div class="mini-stat $(Get-MiniStatVariant $s.SecureBootStatus)"><span class="mi-icon">&#128737;&#65039;</span><span class="mi-val" style="font-size:14px">$(ConvertTo-HtmlSafe $s.SecureBootText)</span><span class="mi-label">Secure Boot</span></div>
              <div class="mini-stat $(Get-MiniStatVariant $s.LocalAcctStatus)"><span class="mi-icon">&#128100;</span><span class="mi-val" style="font-size:13px">$(ConvertTo-HtmlSafe $s.LocalAcctText)</span><span class="mi-label">Local ESXi Users</span></div>
              <div class="mini-stat $(Get-MiniStatVariant $s.SyslogStatus)"><span class="mi-icon">&#128221;</span><span class="mi-val" style="font-size:13px">$(ConvertTo-HtmlSafe $s.SyslogText)</span><span class="mi-label">Syslog Configured</span></div>
              <div class="mini-stat $(Get-MiniStatVariant $s.LogDirStatus)"><span class="mi-icon">&#128193;</span><span class="mi-val" style="font-size:13px">$(ConvertTo-HtmlSafe $s.LogDirText)</span><span class="mi-label">Syslog Log Directory</span></div>
            </div>
          </div>

$backupPanelHtml
        </div>

        <div class="panel" style="border-top-color:#e6a100">
          <h3><span class="n" style="background:#e6a100">&#9888;&#65039;</span>Action Plan - Items Requiring Attention</h3>
$actionPlanBody
          <ul class="standard-notes">
            <li>Continue regular monitoring of vCenter Server, ESXi hosts, storage, and network components.</li>
            <li>Perform standard maintenance activities in line with VMware best practices and change management procedures.</li>
            <li>Periodically review capacity utilization (CPU, memory, storage) to support growth planning.</li>
          </ul>
        </div>

        <div class="panel" style="border-top-color:#1E3A5F">
          <h3><span class="n" style="background:#1E3A5F">&#128203;</span>Summary</h3>
          <p class="summary-text">$(ConvertTo-HtmlSafe $s.SummaryText)</p>
        </div>

        <div class="panel" style="border-top-color:#AD1457">
          <h3><span class="n" style="background:#AD1457">&#129513;</span>Clusters</h3>
          <table class="metrics wide">
            <thead><tr><th>Cluster</th><th>Hosts</th><th>VMs</th><th>CPU %</th><th>Memory %</th></tr></thead>
            <tbody>
$clusterTableRows
            </tbody>
          </table>
        </div>
      </section>
"@
    }) -join "`n"

    $html = @"
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<title>VMware Monthly Health Check - Dashboard</title>
<style>
  body { font-family: Calibri, Arial, sans-serif; background:#eef1f5; color:#1a1a1a; margin:0; padding:0 32px 32px; font-size:16px; line-height:1.4; }

  .masthead { display:flex; align-items:center; justify-content:space-between; background:#fff; border-radius:10px; padding:20px 32px; box-shadow:0 1px 4px rgba(0,0,0,0.14); margin:0 -32px 24px; border-bottom:4px solid #4CAF50; }
  .masthead img { max-height:72px; width:auto; display:block; }

  .filter-bar { display:flex; flex-wrap:wrap; align-items:flex-end; gap:18px; background:#fff; border-radius:10px; padding:16px 20px; box-shadow:0 1px 4px rgba(0,0,0,0.1); margin-bottom:24px; }
  .filter-field { display:flex; flex-direction:column; gap:4px; }
  .filter-field label { font-size:11px; font-weight:bold; color:#666; text-transform:uppercase; letter-spacing:0.5px; }
  .filter-field input, .filter-field select { padding:8px 10px; border:1px solid #ccd3da; border-radius:6px; font-size:14px; font-family:inherit; min-width:180px; background:#fff; color:#1a1a1a; }
  .filter-field input:focus, .filter-field select:focus { outline:2px solid #1565C0; outline-offset:1px; }
  #ovResetFilters { padding:9px 18px; border:none; border-radius:6px; background:#1E3A5F; color:#fff; font-weight:bold; font-size:13px; cursor:pointer; }
  #ovResetFilters:hover { background:#14263F; }
  #ovFilterCount { font-size:12px; color:#777; align-self:center; }
  .ov-card.filtered-out { display:none !important; }
  h1 { color:#1E3A5F; margin:0; font-size:36px; }
  .subtitle { color:#555; margin:6px 0 20px; font-size:16px; }
  .tabs { display:grid; grid-template-columns: repeat(auto-fit, minmax(170px, 1fr)); gap:20px; padding:24px 0 20px; position:sticky; top:0; background:#eef1f5; z-index:10; border-bottom:1px solid #dfe3e8; margin-bottom:32px; }
  .tab { display:flex; flex-direction:column; align-items:center; cursor:pointer; background:none; border:none; padding:0; font-family:inherit; }
  .tab .tab-circle { width:150px; height:150px; border-radius:50%; display:flex; align-items:center; justify-content:center; color:#fff; font-weight:bold; font-size:17px; text-align:center; line-height:1.25; padding:10px; box-sizing:border-box; border:3px solid transparent; }
  .tab.overview-tab .tab-circle { background:#1E3A5F; }
  .tab.active .tab-circle { border-color:#1a1a1a; }
  .page { display:none; }
  .page.active { display:block; }

  .stat-row { display:grid; grid-template-columns: repeat(auto-fit, minmax(170px, 1fr)); gap:20px; margin-bottom:28px; }
  .stat { border-radius:10px; padding:18px 20px; text-align:center; box-shadow:0 1px 4px rgba(0,0,0,0.14); }
  .stat .num { font-size:32px; font-weight:bold; display:block; color:#fff; }
  .stat .label { font-size:14px; margin-top:4px; display:block; color:#fff; }

  .ov-grid { display:grid; grid-template-columns: repeat(auto-fit, minmax(420px, 1fr)); gap:24px; }
  .ov-card { background:#fff; border-radius:10px; padding:24px 26px; box-shadow:0 1px 4px rgba(0,0,0,0.14); border-top:6px solid; cursor:pointer; }
  .ov-card:hover { box-shadow:0 4px 14px rgba(0,0,0,0.18); }
  .ov-head { display:flex; flex-direction:column; align-items:flex-start; gap:10px; margin-bottom:14px; }
  .ov-head h2 { margin:0; font-size:24px; color:#1E3A5F; }
  .ov-link { display:inline-block; margin-top:14px; color:#1E3A5F; font-weight:bold; font-size:14px; }
  .badge { color:#fff; padding:6px 14px; border-radius:6px; font-size:14px; font-weight:bold; white-space:nowrap; display:inline-block; text-align:center; width:280px; }
  .badge.big { font-size:20px; padding:10px 22px; width:420px; }
  .risk-row { display:flex; gap:12px; margin-bottom:16px; flex-wrap:wrap; }
  .risk-row.big { margin:20px 0 28px; }
  .risk-row.big .risk { font-size:18px; padding:10px 20px; }
  .risk { font-size:14px; padding:5px 12px; border-radius:6px; font-weight:bold; }
  .risk-high { background:#fdecea; color:#c62828; }
  .risk-med  { background:#fff6e0; color:#8a6100; }
  .risk-low  { background:#eef2f5; color:#555; }
  .site-hero { border-left:8px solid; padding:14px 0 14px 26px; margin-bottom:8px; }
  .site-hero h1 { font-size:40px; }
  .site-hero .meta { color:#888; font-size:14px; margin-top:10px; }

  .tile-row { display:grid; grid-template-columns: repeat(auto-fit, minmax(170px, 1fr)); gap:20px; margin-bottom:28px; }
  .tile { border-radius:10px; padding:20px 18px; text-align:center; box-shadow:0 1px 4px rgba(0,0,0,0.14); }
  .tile .num { font-size:24px; font-weight:bold; display:block; color:#fff; }
  .tile .label { font-size:14px; margin-top:6px; display:block; color:#fff; }
  .tile .num.on { color:#69F0AE; }
  .tile .num.off { color:#FF8A80; }

  .panel-grid { display:grid; grid-template-columns: repeat(auto-fit, minmax(380px, 1fr)); gap:24px; margin-bottom:24px; }
  .panel { background:#fff; border-radius:10px; padding:26px 28px; box-shadow:0 1px 4px rgba(0,0,0,0.14); margin-bottom:24px; border-top:5px solid #ccc; }
  .status-pill { display:inline-flex; align-items:center; gap:6px; padding:5px 12px; border-radius:14px; font-size:13px; font-weight:bold; }
  .status-pill.ok { background:#e8f5e9; color:#1b5e20; }
  .status-pill.warn { background:#fff6e0; color:#8a6100; }
  .status-pill.bad { background:#fdecea; color:#c62828; }
  .status-pill.info { background:#eef2f5; color:#555; }
  .status-pill .dot { width:8px; height:8px; border-radius:50%; background:currentColor; }
  .panel h3 { margin:0 0 18px; color:#1E3A5F; font-size:19px; display:flex; align-items:center; gap:10px; }
  .panel h3 .n { color:#fff; width:34px; height:34px; border-radius:50%; display:inline-flex; align-items:center; justify-content:center; font-size:17px; flex-shrink:0; box-shadow:0 1px 3px rgba(0,0,0,0.25); }
  .bar-row { margin-bottom:14px; }
  .bar-label { display:flex; justify-content:space-between; font-size:15px; color:#555; margin-bottom:6px; }
  .bar-track { background:#eef1f4; border-radius:7px; height:14px; overflow:hidden; }
  .bar-fill { height:100%; border-radius:7px; }
  .cap-detail { display:flex; gap:18px; font-size:13px; color:#777; margin:6px 0 18px; flex-wrap:wrap; }
  .cap-detail b { color:#444; }

  .mini-grid { display:grid; grid-template-columns: repeat(auto-fit, minmax(120px, 1fr)); gap:12px; }
  .mini-stat { background:#f4f7fa; border-radius:8px; padding:16px 10px; text-align:center; }
  .mini-stat .mi-icon { font-size:24px; display:block; }
  .mini-stat .mi-val { font-weight:bold; font-size:17px; margin:8px 0 2px; color:#1a1a1a; display:block; }
  .mini-stat .mi-label { font-size:12px; color:#777; display:block; }
  .mini-stat.ok { background:#e8f5e9; } .mini-stat.ok .mi-val { color:#1b5e20; }
  .mini-stat.warn { background:#fff6e0; } .mini-stat.warn .mi-val { color:#8a6100; }
  .mini-stat.bad { background:#fdecea; } .mini-stat.bad .mi-val { color:#c62828; }

  table.metrics { width:100%; border-collapse:collapse; font-size:16px; }
  table.metrics td, table.metrics th { padding:10px 6px; border-bottom:1px solid #eee; vertical-align:top; }
  table.metrics td:first-child { color:#666; width:55%; }
  table.metrics td:last-child:not(:first-child) { text-align:right; font-weight:600; }
  table.metrics.wide th { text-align:center; color:#999; font-size:13px; text-transform:uppercase; padding-bottom:10px; }
  table.metrics.wide th:first-child { text-align:left; }
  table.metrics.wide td { text-align:center; }
  table.metrics.wide td:first-child { text-align:left; color:#333; font-weight:600; width:auto; }
  table.metrics.wide td:last-child:not(:first-child) { text-align:center; font-weight:normal; }
  .scroll-box { max-height:340px; overflow-y:auto; border:1px solid #f0f0f0; border-radius:6px; }
  .scroll-box table.metrics.wide { font-size:15px; }
  .scroll-box thead th { position:sticky; top:0; background:#fff; }
  .panel-full { grid-column: 1 / -1; }
  .mini-bar-wrap { display:flex; align-items:center; gap:8px; justify-content:center; }
  .mini-bar-track { width:60px; height:8px; background:#eef1f4; border-radius:4px; overflow:hidden; flex-shrink:0; }
  .mini-bar-fill { height:100%; border-radius:4px; }
  .os-bar-row { display:flex; align-items:center; gap:10px; margin-bottom:8px; }
  .os-name { width:230px; font-size:14px; color:#444; flex-shrink:0; }
  .os-track { flex:1; background:#eef1f4; border-radius:6px; height:14px; overflow:hidden; }
  .os-fill { height:100%; background:#1565C0; border-radius:6px; }
  .os-count { width:36px; text-align:right; font-weight:600; font-size:14px; }
  .action-grid { display:grid; grid-template-columns: repeat(auto-fill, minmax(230px, 1fr)); gap:14px; }
  .action-card { padding:14px 16px; border-radius:8px; background:#fff; border:1px solid #eee; border-left:5px solid #c62828; box-shadow:0 1px 3px rgba(0,0,0,0.08); display:flex; flex-direction:column; }
  .action-card.med { border-left-color:#e6a100; }
  .action-card .ac-head { margin-bottom:8px; }
  .action-card .sev-badge { padding:4px 11px; border-radius:6px; font-size:11.5px; font-weight:bold; white-space:nowrap; background:#fdecea; color:#c62828; }
  .action-card .sev-badge.med { background:#fff6e0; color:#8a6100; }
  .action-card .ac-title { font-weight:bold; font-size:14px; color:#1a1a1a; margin-bottom:5px; line-height:1.3; }
  .action-card .ac-sub { font-size:12.5px; color:#666; }
  .action-card .ac-notes { font-size:12px; color:#8a6100; margin-top:6px; font-style:italic; }
  .action-card .ac-plan { font-size:12.5px; color:#1565C0; margin-top:6px; padding-top:6px; border-top:1px dashed #ddd; }
  .plan-status-badge { padding:2px 9px; border-radius:6px; font-size:10.5px; font-weight:bold; background:#eef2f5; color:#444; margin-left:6px; }
  .standard-notes { list-style:disc; padding-left:20px; color:#666; font-size:14px; margin:14px 0 0; }
  .standard-notes li { margin-bottom:6px; }
  .summary-text { color:#444; font-size:15px; line-height:1.6; }
  .center-callout { text-align:center; padding:8px 0 18px; }
  .backup-flag { margin:18px -28px -26px -28px; padding:10px 0; text-align:center; font-weight:bold; color:#fff; border-radius:0 0 10px 10px; font-size:14px; letter-spacing:0.5px; }
  .backup-flag.healthy { background:#2e7d32; }
  .backup-flag.critical { background:#c62828; }
  .backup-flag.warn { background:#e6a100; }
  footer { margin-top:36px; color:#888; font-size:14px; }
</style>
</head>
<body>
  <div class="masthead">
    <img src="data:image/png;base64,{{SAMI_LOGO_B64}}" alt="SAMI">
    <img src="data:image/png;base64,{{QIDDIYA_LOGO_B64}}" alt="Qiddiya">
  </div>
  <h1>VMware Monthly Health Check - Dashboard</h1>
  <p class="subtitle">Reporting Period: $(ConvertTo-HtmlSafe $PeriodDisplay) - Generated $(ConvertTo-HtmlSafe $RunDateDisplay) - $($summaries.Count) site(s)</p>

  <nav class="tabs">
    $tabButtons
  </nav>

  <section class="page active" id="page-overview">
    <div class="stat-row">
      <div class="stat" style="background:#2e7d32"><span class="num">$($healthCounts.Healthy)</span><span class="label">Healthy Sites</span></div>
      <div class="stat" style="background:#e6a100"><span class="num">$($healthCounts.Warning)</span><span class="label">Sites with Warnings</span></div>
      <div class="stat" style="background:#c62828"><span class="num">$($healthCounts.Critical)</span><span class="label">Sites Critical</span></div>
      <div class="stat" style="background:#BF360C"><span class="num">$totalHigh</span><span class="label">Total High Risk Issues</span></div>
      <div class="stat" style="background:#37474F"><span class="num">$totalMedium</span><span class="label">Total Medium Risk Issues</span></div>
      <div class="stat" style="background:#1565C0"><span class="num">$totalHosts</span><span class="label">Total ESXi Hosts</span></div>
      <div class="stat" style="background:#00897B"><span class="num">$totalVMs</span><span class="label">Total VMs</span></div>
    </div>

    <div class="filter-bar">
      <div class="filter-field">
        <label for="ovSearch">Search</label>
        <input type="text" id="ovSearch" placeholder="Site name...">
      </div>
      <div class="filter-field">
        <label for="ovStatusFilter">Status</label>
        <select id="ovStatusFilter">
          <option value="all">All statuses</option>
          <option value="Healthy">Healthy</option>
          <option value="Warning">Warning</option>
          <option value="Critical">Critical</option>
        </select>
      </div>
      <div class="filter-field">
        <label for="ovIssuesFilter">Issues</label>
        <select id="ovIssuesFilter">
          <option value="all">All sites</option>
          <option value="yes">Only sites with open issues</option>
        </select>
      </div>
      <button id="ovResetFilters" onclick="resetOverviewFilters()">Reset filters</button>
      <span id="ovFilterCount"></span>
    </div>

    <div class="ov-grid">
$overviewCards
    </div>
  </section>

$sitePages

  <footer>VMware_Monthly_HealthCheck.ps1 - build $(ConvertTo-HtmlSafe $ScriptBuild)</footer>

<script>
function showPage(slug) {
  document.querySelectorAll('.page').forEach(function(el){ el.classList.remove('active'); });
  document.querySelectorAll('.tab').forEach(function(el){ el.classList.remove('active'); });
  var page = document.getElementById('page-' + slug);
  var tab = document.getElementById('tab-' + slug);
  if (page) { page.classList.add('active'); }
  if (tab) { tab.classList.add('active'); }
  window.scrollTo(0, 0);
}

function applyOverviewFilters() {
  var search = document.getElementById('ovSearch').value.trim().toLowerCase();
  var status = document.getElementById('ovStatusFilter').value;
  var issuesEl = document.getElementById('ovIssuesFilter');
  var issues = issuesEl ? issuesEl.value : 'all';
  var cards = document.querySelectorAll('.ov-card');
  var shown = 0;
  cards.forEach(function(card) {
    var site = (card.getAttribute('data-site') || '').toLowerCase();
    var cardStatus = card.getAttribute('data-status') || '';
    var cardIssues = card.getAttribute('data-issues') || 'no';
    var matchesSearch = !search || site.indexOf(search) !== -1;
    var matchesStatus = status === 'all' || cardStatus === status;
    var matchesIssues = issues === 'all' || cardIssues === issues;
    if (matchesSearch && matchesStatus && matchesIssues) {
      card.classList.remove('filtered-out');
      shown++;
    } else {
      card.classList.add('filtered-out');
    }
  });
  var countEl = document.getElementById('ovFilterCount');
  if (countEl) { countEl.textContent = shown + ' of ' + cards.length + ' site(s) shown'; }
}

function resetOverviewFilters() {
  document.getElementById('ovSearch').value = '';
  document.getElementById('ovStatusFilter').value = 'all';
  var issuesEl = document.getElementById('ovIssuesFilter');
  if (issuesEl) { issuesEl.value = 'all'; }
  applyOverviewFilters();
}

document.addEventListener('DOMContentLoaded', function() {
  var searchEl = document.getElementById('ovSearch');
  var statusEl = document.getElementById('ovStatusFilter');
  var issuesEl = document.getElementById('ovIssuesFilter');
  if (searchEl) { searchEl.addEventListener('input', applyOverviewFilters); }
  if (statusEl) { statusEl.addEventListener('change', applyOverviewFilters); }
  if (issuesEl) { issuesEl.addEventListener('change', applyOverviewFilters); }
  applyOverviewFilters();
});
</script>
</body>
</html>
"@

    $html = $html.Replace('{{SAMI_LOGO_B64}}', $SamiLogoBase64).Replace('{{QIDDIYA_LOGO_B64}}', $QiddiyaLogoBase64)

    $dashboardPath = Join-Path $OutputPath "VMware_Monthly_HealthCheck_Dashboard_$PeriodFileTag.html"
    $html | Out-File -FilePath $dashboardPath -Encoding UTF8
    Write-Host "Dashboard written: $dashboardPath" -ForegroundColor Cyan
}

# Sets an EPPlus cell color without betting on one specific SetColor overload - ImportExcel's own
# -TitleBackgroundColor/-ConditionalText/Set-ExcelRange all go through SetColor(Color), which
# fails on this installed EPPlus build ("Cannot find an overload for 'SetColor' and the argument
# count: '1'"), meaning whichever EPPlus version a given machine has doesn't necessarily expose
# that exact overload. Rather than guessing a single replacement signature, this tries several
# known-possible overloads in turn - but NOT applying an overload is not the same as it applying
# the WRONG color without erroring (e.g. a string overload silently resolving to a theme/indexed
# color instead of the literal RGB value, as happened in testing - no exception, wrong color).
# So after each attempt, the actually-applied color is read back via .Rgb and compared against
# what was asked for; only a verified match is accepted, otherwise the next overload is tried.
# Returns $true only once a verified match is found, $false if none match (callers treat that as
# "coloring skipped" rather than a failure - never blocks the workbook).
function Set-ExcelColorByte {
    param([Parameter(Mandatory)]$ColorObj, [Parameter(Mandatory)][string]$Hex)
    $Hex = $Hex.ToUpper()
    $r = [System.Convert]::ToByte($Hex.Substring(0,2), 16)
    $g = [System.Convert]::ToByte($Hex.Substring(2,2), 16)
    $b = [System.Convert]::ToByte($Hex.Substring(4,2), 16)
    $attempts = @(
        { $ColorObj.SetColor([byte]255, $r, $g, $b) }
        { $ColorObj.SetColor([System.Drawing.Color]::FromArgb($r, $g, $b)) }
        { $ColorObj.SetColor("#$Hex") }
        { $ColorObj.SetColor($Hex) }
        { $ColorObj.SetColor([System.Drawing.ColorTranslator]::FromHtml("#$Hex")) }
    )
    foreach ($attempt in $attempts) {
        try {
            & $attempt
            if ($ColorObj.Rgb -and $ColorObj.Rgb.ToUpper().EndsWith($Hex)) { return $true }
        } catch { }
    }
    return $false
}

# Draws a thin black border around every cell in a range (header through last data row, all
# columns) - plain property assignments, not a method-overload call, so unlike color-setting this
# doesn't need the fallback-attempt treatment above.
function Set-FullBorder {
    param([Parameter(Mandatory)]$Worksheet, [Parameter(Mandatory)][int]$FirstRow, [Parameter(Mandatory)][int]$LastRow, [Parameter(Mandatory)][int]$ColumnCount)
    try {
        $range = $Worksheet.Cells[$FirstRow, 1, $LastRow, $ColumnCount]
        $range.Style.Border.Top.Style    = [OfficeOpenXml.Style.ExcelBorderStyle]::Thin
        $range.Style.Border.Bottom.Style = [OfficeOpenXml.Style.ExcelBorderStyle]::Thin
        $range.Style.Border.Left.Style   = [OfficeOpenXml.Style.ExcelBorderStyle]::Thin
        $range.Style.Border.Right.Style  = [OfficeOpenXml.Style.ExcelBorderStyle]::Thin
    } catch { Write-Warning "Could not add cell borders (cosmetic only): $($_.Exception.Message)" }
}

# Light alternating row banding (white / light blue-gray) on data rows, matching the approved
# sample. Must be called BEFORE Set-IssuesDataColors/Set-SummaryDataColors so those calls'
# Severity/Status/count cell colors overwrite the banding on just those columns, same as the
# original sample.
function Set-RowBanding {
    param([Parameter(Mandatory)]$Worksheet, [Parameter(Mandatory)][int]$HeaderRow, [Parameter(Mandatory)][int]$LastRow, [Parameter(Mandatory)][int]$ColumnCount)
    try {
        for ($r = $HeaderRow + 1; $r -le $LastRow; $r++) {
            if ((($r - $HeaderRow) % 2) -eq 0) {
                for ($c = 1; $c -le $ColumnCount; $c++) {
                    $cell = $Worksheet.Cells[$r, $c]
                    $cell.Style.Fill.PatternType = [OfficeOpenXml.Style.ExcelFillStyle]::Solid
                    Set-ExcelColorByte -ColorObj $cell.Style.Fill.BackgroundColor -Hex 'F2F4F7' | Out-Null
                }
            }
        }
    } catch { Write-Warning "Could not add row banding (cosmetic only): $($_.Exception.Message)" }
}

# Writes and styles the 2-row banner above the header row - a navy title row, then a separate
# plain-white italic subtitle row with the generation date/period (matching the approved sample's
# two-row banner, not one combined row). Written manually (not via Export-Excel's own -Title,
# which only produces a single row) - Export-Excel is called with -StartRow 3 so the header lands
# at row 3, leaving rows 1-2 blank for this to fill in.
function Set-TitleBanner {
    param([Parameter(Mandatory)]$Worksheet, [Parameter(Mandatory)][int]$ColumnCount, [Parameter(Mandatory)][string]$Title, [Parameter(Mandatory)][string]$Subtitle)
    try {
        $Worksheet.Cells[1, 1, 1, $ColumnCount].Merge = $true
        $Worksheet.Cells[1,1].Value = $Title
        $Worksheet.Cells[1,1].Style.Font.Bold = $true
        $Worksheet.Cells[1,1].Style.Font.Size = 14
        $Worksheet.Cells[1,1].Style.Fill.PatternType = [OfficeOpenXml.Style.ExcelFillStyle]::Solid
        Set-ExcelColorByte -ColorObj $Worksheet.Cells[1,1].Style.Fill.BackgroundColor -Hex '1E3A5F' | Out-Null
        Set-ExcelColorByte -ColorObj $Worksheet.Cells[1,1].Style.Font.Color -Hex 'FFFFFF' | Out-Null
        $Worksheet.Row(1).Height = 26

        $Worksheet.Cells[2, 1, 2, $ColumnCount].Merge = $true
        $Worksheet.Cells[2,1].Value = $Subtitle
        $Worksheet.Cells[2,1].Style.Font.Italic = $true
        $Worksheet.Row(2).Height = 18
    } catch { Write-Warning "Could not write the title banner (cosmetic only): $($_.Exception.Message)" }
}

# Styles a worksheet's header row (bold, white text, dark navy fill) after Export-Excel has
# already written it. Finds the header row by searching for it instead of assuming a fixed row
# number, since the title row pushes it down.
function Set-IssuesHeaderStyle {
    param([Parameter(Mandatory)]$Worksheet, [Parameter(Mandatory)][int]$ColumnCount)
    $headerRow = 1
    for ($r = 1; $r -le 5; $r++) { if ($Worksheet.Cells[$r,1].Value -eq 'Site') { $headerRow = $r; break } }
    try {
        for ($c = 1; $c -le $ColumnCount; $c++) {
            $cell = $Worksheet.Cells[$headerRow, $c]
            $cell.Style.Font.Bold = $true
            $cell.Style.Fill.PatternType = [OfficeOpenXml.Style.ExcelFillStyle]::Solid
            Set-ExcelColorByte -ColorObj $cell.Style.Fill.BackgroundColor -Hex '14263F' | Out-Null
            Set-ExcelColorByte -ColorObj $cell.Style.Font.Color -Hex 'FFFFFF' | Out-Null
        }
    } catch {
        Write-Warning "Could not color the header row (cosmetic only, workbook still written): $($_.Exception.Message)"
    }
    return $headerRow
}

# Colors each Issues-sheet data row's Severity (col B) and Status (col I) cell by its literal text
# value - done as static per-cell coloring at generation time rather than Excel conditional
# formatting rules (-ConditionalText), since that ImportExcel feature goes through the same broken
# color path described above.
function Set-IssuesDataColors {
    param([Parameter(Mandatory)]$Worksheet, [Parameter(Mandatory)][int]$HeaderRow, [Parameter(Mandatory)][int]$LastRow, [int]$StatusColumn = 10)
    $sevColors    = @{ 'Critical' = 'B8860B'; 'Warning' = '0F766E' }
    $statusColors = @{ 'Open' = 'B8860B'; 'In Progress' = '0F766E'; 'Resolved' = '1B5E20' }
    try {
        for ($r = $HeaderRow + 1; $r -le $LastRow; $r++) {
            $sevCell = $Worksheet.Cells[$r, 2]
            $sevHex = $sevColors[[string]$sevCell.Value]
            if ($sevHex) {
                $sevCell.Style.Font.Bold = $true
                $sevCell.Style.Fill.PatternType = [OfficeOpenXml.Style.ExcelFillStyle]::Solid
                Set-ExcelColorByte -ColorObj $sevCell.Style.Fill.BackgroundColor -Hex $sevHex | Out-Null
                Set-ExcelColorByte -ColorObj $sevCell.Style.Font.Color -Hex 'FFFFFF' | Out-Null
            }
            $statusCell = $Worksheet.Cells[$r, $StatusColumn]
            $statusHex = $statusColors[[string]$statusCell.Value]
            if ($statusHex) {
                $statusCell.Style.Font.Bold = $true
                $statusCell.Style.Fill.PatternType = [OfficeOpenXml.Style.ExcelFillStyle]::Solid
                Set-ExcelColorByte -ColorObj $statusCell.Style.Fill.BackgroundColor -Hex $statusHex | Out-Null
                Set-ExcelColorByte -ColorObj $statusCell.Style.Font.Color -Hex 'FFFFFF' | Out-Null
            }
        }
    } catch { Write-Warning "Could not color Severity/Status cells (cosmetic only): $($_.Exception.Message)" }
}

# Colors the Summary sheet's Critical/Warning count cells (col B/C) - gold/teal when the count is
# above zero, dark green at zero - same reasoning as Set-IssuesDataColors above.
function Set-SummaryDataColors {
    param([Parameter(Mandatory)]$Worksheet, [Parameter(Mandatory)][int]$HeaderRow, [Parameter(Mandatory)][int]$LastRow)
    try {
        for ($r = $HeaderRow + 1; $r -le $LastRow; $r++) {
            $critCell = $Worksheet.Cells[$r, 2]
            $critVal = 0; [void][int]::TryParse([string]$critCell.Value, [ref]$critVal)
            $critCell.Style.Font.Bold = $true
            $critCell.Style.Fill.PatternType = [OfficeOpenXml.Style.ExcelFillStyle]::Solid
            Set-ExcelColorByte -ColorObj $critCell.Style.Fill.BackgroundColor -Hex $(if ($critVal -gt 0) { 'B8860B' } else { '1B5E20' }) | Out-Null
            Set-ExcelColorByte -ColorObj $critCell.Style.Font.Color -Hex 'FFFFFF' | Out-Null

            $warnCell = $Worksheet.Cells[$r, 3]
            $warnVal = 0; [void][int]::TryParse([string]$warnCell.Value, [ref]$warnVal)
            $warnCell.Style.Font.Bold = $true
            $warnCell.Style.Fill.PatternType = [OfficeOpenXml.Style.ExcelFillStyle]::Solid
            Set-ExcelColorByte -ColorObj $warnCell.Style.Fill.BackgroundColor -Hex $(if ($warnVal -gt 0) { '0F766E' } else { '1B5E20' }) | Out-Null
            Set-ExcelColorByte -ColorObj $warnCell.Style.Font.Color -Hex 'FFFFFF' | Out-Null
        }
    } catch { Write-Warning "Could not color Summary Critical/Warning cells (cosmetic only): $($_.Exception.Message)" }
}

# Writes the Issues workbook (.xlsx) - every Warning/Critical finding across all sites in one
# tracked remediation list (Summary sheet + itemized Issues sheet). Installs the ImportExcel
# module itself the first time it's missing.
function Export-IssuesWorkbook {
    param(
        [Parameter(Mandatory)][object[]]$Summaries,
        [Parameter(Mandatory)][string]$OutputPath,
        [Parameter(Mandatory)][string]$RunDateDisplay,
        [Parameter(Mandatory)][string]$PeriodText,
        [Parameter(Mandatory)][string]$FileTag
    )

    if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
        Write-Host "ImportExcel module not found - installing it now (one-time, needs internet access)..." -ForegroundColor Yellow
        try {
            [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
            if (-not (Get-PackageProvider -Name NuGet -ListAvailable -ErrorAction SilentlyContinue)) {
                Install-PackageProvider -Name NuGet -MinimumVersion 2.8.5.201 -Scope CurrentUser -Force | Out-Null
            }
            Install-Module -Name ImportExcel -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop
            Write-Host "ImportExcel installed." -ForegroundColor Green
        } catch {
            throw "Could not install the ImportExcel module automatically ($($_.Exception.Message)). Install it manually once: Install-Module ImportExcel -Scope CurrentUser"
        }
    }
    Import-Module ImportExcel -ErrorAction Stop

    $rows = @(
        foreach ($s in $Summaries) {
            foreach ($ai in @($s.ActionItems)) {
                [pscustomobject]@{
                    Site                      = $s.Site
                    Severity                  = if ($ai.Severity -eq 'High') { 'Critical' } else { 'Warning' }
                    Area                      = $(if ($ai.Area) { $ai.Area } else { 'General' })
                    Object                    = $ai.Object
                    Cluster                   = $(if ($ai.Cluster) { $ai.Cluster } else { '' })
                    Issue                     = $ai.Item
                    'Current Value / Finding' = $ai.Value
                    'Recommended Action'      = $(if ($ai.Notes) { $ai.Notes } else { 'Review and remediate per standard procedure.' })
                    'Date Identified'         = $RunDateDisplay
                    Status                    = 'Open'
                    Owner                     = ''
                }
            }
        }
    )
    $hasIssues = $rows.Count -gt 0
    if (-not $hasIssues) {
        $rows = @([pscustomobject]@{
            Site = '(none)'; Severity = ''; Area = ''; Object = ''; Cluster = ''
            Issue = 'No Warning/Critical findings in this run'
            'Current Value / Finding' = ''; 'Recommended Action' = ''
            'Date Identified' = $RunDateDisplay; Status = ''; Owner = ''
        })
    }

    $excelPath = Join-Path $OutputPath "$FileTag.xlsx"
    if (Test-Path $excelPath) { Remove-Item $excelPath -Force }

    # ---- Summary sheet (written first so it lands as the first/leftmost tab) -------------------
    # No -TitleBackgroundColor/-ConditionalText passed to Export-Excel here - those ImportExcel
    # features go through the single-argument SetColor overload that this installed EPPlus build
    # doesn't have. All coloring below is done afterward via Set-ExcelColorByte instead.
    $summaryRows = @(foreach ($s in $Summaries) {
        $ais  = @($s.ActionItems)
        $crit = @($ais | Where-Object { $_.Severity -eq 'High' }).Count
        $warn = @($ais | Where-Object { $_.Severity -eq 'Medium' }).Count
        [pscustomobject]@{ Site = $s.Site; Critical = $crit; Warning = $warn; 'Total Open Issues' = $crit + $warn }
    })
    $summaryRows += [pscustomobject]@{
        Site     = 'Total'
        Critical = ($summaryRows | Measure-Object -Property Critical -Sum).Sum
        Warning  = ($summaryRows | Measure-Object -Property Warning -Sum).Sum
        'Total Open Issues' = ($summaryRows | Measure-Object -Property 'Total Open Issues' -Sum).Sum
    }

    $sumPkg = $summaryRows | Export-Excel -Path $excelPath -WorksheetName 'Summary' -StartRow 3 -TableStyle None -BoldTopRow -AutoSize -PassThru
    $sumWs = $sumPkg.Workbook.Worksheets['Summary']
    Set-TitleBanner -Worksheet $sumWs -ColumnCount 4 -Title 'VMware Health Check - Issues Summary by Site' -Subtitle "Generated: $RunDateDisplay  |  $PeriodText"
    $sumHeaderRow = Set-IssuesHeaderStyle -Worksheet $sumWs -ColumnCount 4
    $sumLastRow = $sumHeaderRow + $summaryRows.Count
    Set-RowBanding -Worksheet $sumWs -HeaderRow $sumHeaderRow -LastRow $sumLastRow -ColumnCount 4
    Set-SummaryDataColors -Worksheet $sumWs -HeaderRow $sumHeaderRow -LastRow $sumLastRow
    Set-FullBorder -Worksheet $sumWs -FirstRow $sumHeaderRow -LastRow $sumLastRow -ColumnCount 4
    Close-ExcelPackage $sumPkg

    # ---- Issues sheet (full itemized list, one row per open finding) -----------------------------
    $pkg = $rows | Export-Excel -Path $excelPath -WorksheetName 'Issues' -StartRow 3 -TableStyle None -BoldTopRow -AutoFilter -PassThru

    $ws = $pkg.Workbook.Worksheets['Issues']
    Set-TitleBanner -Worksheet $ws -ColumnCount 11 -Title 'VMware Health Check - Issues Requiring Action' -Subtitle "Generated: $RunDateDisplay  |  $PeriodText"
    $headerRow = Set-IssuesHeaderStyle -Worksheet $ws -ColumnCount 11
    $lastRow = $headerRow + $rows.Count
    Set-RowBanding -Worksheet $ws -HeaderRow $headerRow -LastRow $lastRow -ColumnCount 11
    Set-IssuesDataColors -Worksheet $ws -HeaderRow $headerRow -LastRow $lastRow -StatusColumn 10

    $widths = @(16,11,13,24,18,26,34,46,15,13,14)
    try { for ($c = 1; $c -le $widths.Count; $c++) { $ws.Column($c).Width = $widths[$c - 1] } }
    catch { Write-Warning "Could not set column widths (cosmetic only): $($_.Exception.Message)" }

    try {
        for ($r = $headerRow + 1; $r -le $lastRow; $r++) {
            $ws.Cells[$r,7].Style.WrapText = $true
            $ws.Cells[$r,8].Style.WrapText = $true
        }
    } catch { Write-Warning "Could not enable word-wrap (cosmetic only): $($_.Exception.Message)" }

    try { $ws.View.FreezePanes($headerRow + 1, 1) }
    catch { Write-Warning "Could not freeze the header row (cosmetic only): $($_.Exception.Message)" }

    if ($hasIssues) {
      try {
        $dv = $ws.DataValidations.AddListValidation("J$($headerRow + 1):J$lastRow")
        $dv.Formula.Values.Add('Open')
        $dv.Formula.Values.Add('In Progress')
        $dv.Formula.Values.Add('Resolved')
      } catch { Write-Warning "Could not add the Status dropdown (cosmetic only): $($_.Exception.Message)" }
    }

    Set-FullBorder -Worksheet $ws -FirstRow $headerRow -LastRow $lastRow -ColumnCount 11

    Close-ExcelPackage $pkg
    Write-Host "Issues workbook written: $excelPath" -ForegroundColor Cyan
}


# ============================================================================
# 4. OUTPUT: HTML DASHBOARD and/or ISSUES EXCEL WORKBOOK, per the -Mode menu above
# ============================================================================
# Sites listed in -DashboardSiteOrder appear in that exact order; any connected site NOT in
# the list is appended afterward, alphabetically, so a new/unlisted site still shows up rather
# than being silently dropped. Computed once here and shared by both outputs below.
$SiteLabels = $Global:AllResults | Select-Object -ExpandProperty Site -Unique
$orderIndex = @{}
for ($i = 0; $i -lt $DashboardSiteOrder.Count; $i++) { $orderIndex[$DashboardSiteOrder[$i]] = $i }
$Summaries = @($SiteLabels | ForEach-Object { Get-SiteDashboardSummary -SiteLabel $_ } | Where-Object { $_ } |
    Sort-Object @{Expression = { if ($orderIndex.ContainsKey($_.Site)) { $orderIndex[$_.Site] } else { 9999 } }}, Site)

if ($Mode -in '1','3') {
    Invoke-SafeCheck -CheckName 'Dashboard generation' -VCenter 'n/a' -Site 'n/a' -ObjectName 'Dashboard' -Script {
        Write-DashboardHtml -Summaries $Summaries -OutputPath $OutputPath -RunDateDisplay $RunDateDisplay -ScriptBuild $ScriptBuild
    }
}
if ($Mode -in '2','3') {
    Invoke-SafeCheck -CheckName 'Issues workbook generation' -VCenter 'n/a' -Site 'n/a' -ObjectName 'Issues Workbook' -Script {
        Export-IssuesWorkbook -Summaries $Summaries -OutputPath $OutputPath -RunDateDisplay $RunDateDisplay `
            -PeriodText "Reporting Period: $PeriodDisplay" -FileTag "VMware_Monthly_HealthCheck_Issues_$PeriodFileTag"
    }
}

# ============================================================================
# 5. OUTPUT: LOG FILE (written last so it also captures any dashboard-generation failure)
# ============================================================================
$LogPath = Join-Path $OutputPath "VMware_Monthly_HealthCheck_$PeriodFileTag.log"
$LogLines = @()
$LogLines += "VMware Monthly Health Check run - $($ScriptStart.ToString('u')) - build $ScriptBuild"
$LogLines += "Reporting period: $PeriodDisplay"
$LogLines += "Sites processed: $($SiteLabels -join ', ')"
$LogLines += "Total findings collected: $($Global:AllResults.Count)"
$LogLines += "Total collection failures: $($Global:FailureLog.Count)"
$LogLines += "----------------------------------------------------------------"
foreach ($f in $Global:FailureLog) {
    $LogLines += "$($f.Timestamp) | $($f.Site) | $($f.VCenter) | $($f.Object) | $($f.Check) | $($f.Error)"
}
$LogLines | Out-File -FilePath $LogPath -Encoding UTF8
Write-Host "Log written: $LogPath" -ForegroundColor Cyan

Write-Host "`nDone. Findings: $($Global:AllResults.Count) | Failures: $($Global:FailureLog.Count) | Duration: $([Math]::Round(((Get-Date)-$ScriptStart).TotalMinutes,1)) min" -ForegroundColor Green
