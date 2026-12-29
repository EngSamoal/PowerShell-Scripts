#Requires -Version 5.1
<#
.SYNOPSIS
    VMware Monthly Health Check - AMC-only collector. Read-only PowerCLI collection for the AMC
    (SceneCinema) site, meant to run from a jump server inside AMC's network. Exports collected
    findings to a JSON file for VMware_Monthly_HealthCheck_Consolidate.ps1 to merge into the final
    combined dashboard - this script does NOT produce an HTML dashboard itself.

.DESCRIPTION
    Split out of VMware_Monthly_HealthCheck.ps1 because the main jump server cannot reliably reach
    AMC's vCenter. Run this script from a jump server inside AMC instead (where amc-vc.amc.local
    IS reachable), run VMware_Monthly_HealthCheck_Other.ps1 from the main jump server for every
    other site, then run VMware_Monthly_HealthCheck_Consolidate.ps1 with both JSON exports to
    produce ONE combined dashboard, identical in style/format to the single-script version.

    What gets collected per host/cluster/datastore/VM is unchanged from
    VMware_Monthly_HealthCheck.ps1 - see that script's own .DESCRIPTION for the full panel list.
    This script only changes WHERE the collected findings end up: a JSON export instead of an
    HTML dashboard.

    - Uses whatever vCenter session is already connected (Connect-VIServer done beforehand) -
      normally just amc-vc.amc.local from the AMC jump server.
    - As a safeguard, any connected vCenter whose resolved site label is NOT -AmcSiteLabel
      (default 'SceneCinema') is skipped here with a warning instead of collected, in case this
      is ever run somewhere both AMC and other sites are reachable - avoids double-collecting a
      site VMware_Monthly_HealthCheck_Other.ps1 already covers.
    - NEVER writes/modifies anything in vCenter. Every cmdlet used below is read-only.

.NOTES
    Run order: this script (from the AMC jump server) and VMware_Monthly_HealthCheck_Other.ps1
    (from the main jump server), in either order, each with the SAME -StartDate/-EndDate, then
    VMware_Monthly_HealthCheck_Consolidate.ps1 pointed at both JSON exports.

    -SiteMapPath (default C:\temp\VMware_Weekly_Health_Check_SiteMap.xml) is loaded automatically if present - see
    VMware_Monthly_HealthCheck.ps1's .NOTES for the expected XML shape (AMC's entry there maps
    amc-vc.amc.local -> SceneCinema).

.EXAMPLE
    # From the AMC jump server, already connected: Connect-VIServer amc-vc.amc.local
    .\VMware_Monthly_HealthCheck_AMC.ps1 -StartDate '1-September-2026' -EndDate '30-September-2026'
#>

[CmdletBinding()]
param(
    # Monthly reporting interval - MUST match what's passed to VMware_Monthly_HealthCheck_Other.ps1
    # for this run, so the consolidated dashboard covers one consistent period across all sites.
    [string]$StartDate,
    [string]$EndDate,

    # Maps a connected vCenter server (Name as shown in $global:DefaultVIServers) to a friendly
    # site label used in the export/dashboard. See VMware_Monthly_HealthCheck.ps1's .NOTES.
    [hashtable]$SiteMap = @{},
    [string]$SiteMapPath = 'C:\temp\VMware_Weekly_Health_Check_SiteMap.xml',

    # Site label that identifies AMC once resolved via -SiteMap/-SiteMapPath. Any OTHER connected
    # vCenter that resolves to a different label is skipped here (not collected), so it is never
    # double-counted with VMware_Monthly_HealthCheck_Other.ps1.
    [string]$AmcSiteLabel = 'SceneCinema',

    [string]$OutputPath = (Join-Path $PSScriptRoot "VMware_HealthCheck_Exports"),

    # Local ESXi accounts considered normal/expected; anything extra found on a host is flagged.
    [string[]]$ExpectedLocalAccounts = @('root','dcui','vpxuser'),

    # Cluster names to skip entirely - matched by exact cluster name, case-insensitive.
    [string[]]$ExcludeClusters = @('RGL'),

    # Configurable thresholds - NOT vendor/company-defined standards. Raw values are always
    # collected regardless of these; these only drive the Warning/Critical flag shown alongside them.
    [double]$CapacityWarningPct    = 80,
    [double]$CapacityCriticalPct   = 90,
    [int]$LicenseExpiryWarningDays = 30,

    # Not used by the monthly report - kept only for parameter compatibility.
    [int]$PerfHistoryHours = 24
)

$ScriptBuild = '2026-12-01-01-amc-collector'
Write-Host "VMware_Monthly_HealthCheck_AMC.ps1 - build $ScriptBuild" -ForegroundColor Magenta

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

    # Safeguard: only collect AMC here - everything else is handled by the "Other" script.
    if ($Site -ne $AmcSiteLabel) {
        Write-Host "Skipping $Site ($VCName) - not AMC; collected by VMware_Monthly_HealthCheck_Other.ps1 instead." -ForegroundColor Yellow
        continue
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
# 4. OUTPUT: JSON EXPORT (for VMware_Monthly_HealthCheck_Consolidate.ps1 to merge - this script
#    does NOT produce an HTML dashboard itself)
# ============================================================================
$SiteLabels = $Global:AllResults | Select-Object -ExpandProperty Site -Unique
if ($SiteLabels.Count -eq 0) {
    Write-Warning "No findings were collected for '$AmcSiteLabel' - check that amc-vc.amc.local (or whatever vCenter resolves to that site label) is connected and reachable from this jump server."
}
Invoke-SafeCheck -CheckName 'Findings export' -VCenter 'n/a' -Site 'n/a' -ObjectName 'Export' -Script {
    $Export = [ordered]@{
        ScriptBuild    = $ScriptBuild
        CollectorRole  = 'AMC'
        CollectedAt    = $ScriptStart.ToString('o')
        RunDateDisplay = $RunDateDisplay
        PeriodDisplay  = $PeriodDisplay
        PeriodFileTag  = $PeriodFileTag
        PeriodStart    = $PeriodStart.ToString('o')
        PeriodEnd      = $PeriodEnd.ToString('o')
        SiteLabels     = @($SiteLabels)
        SiteClusterMap = $Global:SiteClusterMap
        Findings       = @($Global:AllResults)
        FailureLog     = @($Global:FailureLog)
    }
    $jsonPath = Join-Path $OutputPath "VMware_HealthCheck_AMC_Export_$PeriodFileTag.json"
    $Export | ConvertTo-Json -Depth 8 | Out-File -FilePath $jsonPath -Encoding UTF8
    Write-Host "Findings export written: $jsonPath" -ForegroundColor Cyan
    Write-Host "Pass this file to VMware_Monthly_HealthCheck_Consolidate.ps1 -FindingsJsonPaths (together with the Other script's export) to build the combined dashboard." -ForegroundColor Cyan
}

# ============================================================================
# 5. OUTPUT: LOG FILE (written last so it also captures any export failure)
# ============================================================================
$LogPath = Join-Path $OutputPath "VMware_Monthly_HealthCheck_AMC_$PeriodFileTag.log"
$LogLines = @()
$LogLines += "VMware Monthly Health Check - AMC collector run - $($ScriptStart.ToString('u')) - build $ScriptBuild"
$LogLines += "Reporting period: $PeriodDisplay"
$LogLines += "Sites collected: $($SiteLabels -join ', ')"
$LogLines += "Total findings collected: $($Global:AllResults.Count)"
$LogLines += "Total collection failures: $($Global:FailureLog.Count)"
$LogLines += "----------------------------------------------------------------"
foreach ($f in $Global:FailureLog) {
    $LogLines += "$($f.Timestamp) | $($f.Site) | $($f.VCenter) | $($f.Object) | $($f.Check) | $($f.Error)"
}
$LogLines | Out-File -FilePath $LogPath -Encoding UTF8
Write-Host "Log written: $LogPath" -ForegroundColor Cyan

Write-Host "`nDone. Findings: $($Global:AllResults.Count) | Failures: $($Global:FailureLog.Count) | Duration: $([Math]::Round(((Get-Date)-$ScriptStart).TotalMinutes,1)) min" -ForegroundColor Green
