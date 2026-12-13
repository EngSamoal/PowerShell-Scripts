<#
    Deploy-SQLServer.ps1

    Checks (and, once configured, installs/upgrades) SQL Server across a list of Windows VMs in
    vCenter, using PowerCLI Guest Operations (VMware Tools) exclusively - no WinRM, same approach
    as Deploy-SplunkUniversalForwarder.ps1 in this repo, and the same dashboard style/output.

    Prerequisites:
      - Already connected to the target vCenter via Connect-VIServer before running this script.
      - VMware Tools running in every target guest, with a local-administrator guest account
        credential exported to $GuestCredentialPath via Export-Clixml (same wincred.xml used by
        the Splunk deploy script).
      - vmlist.txt with one VM name per line (same file/format as the Splunk deploy script).

    SCOPE - CheckOnly vs real install:
      -CheckOnly is fully working today and checks for ANYTHING SQL-related, not just a running
      Database Engine: it enumerates whatever SQL Server Database Engine instance(s) exist on each
      VM (named or default, no assumption of exactly one) with service status/version/edition; any
      other SQL-related installed software (SSMS, ODBC Driver for SQL Server, SQL Server Native
      Client, SSRS/SSAS/SSIS, LocalDB, command line utilities, etc.) via the installed-programs
      registry; and any SQL-named Windows service not already tied to a Database Engine instance
      (e.g. SQL Server Browser/Agent). If $RequiredSqlVersion below is set, Database Engine
      instances are flagged compliant/outdated/newer-than-required, same logic style as the Splunk
      script - other SQL-related software/services are reported informationally (Action=Detected).

      The real install/upgrade path is NOT YET IMPLEMENTED. Unlike the Splunk UF (a single
      portable .msi copyable with one guest-ops file transfer), a real SQL Server setup needs its
      full install media (setup.exe plus all its companion cab/resource files, not just the one
      .exe) reachable by the guest - either already staged on each VM/a share, or mounted as a
      CD/DVD from a datastore ISO via PowerCLI's Set-CDDrive (not guest-ops). Which of those
      applies to this environment, plus real values for $SqlSetupExePath /
      $SqlConfigurationFilePath / $SqlSaPasswordPath below, needs to be confirmed before that part
      can be built for real - guessing at it would risk silently doing the wrong thing to a
      database server. Until then, running this script WITHOUT -CheckOnly aborts immediately with
      a clear message instead of attempting anything.

    SECURITY:
      If/when the install path is implemented, the SQL sa/service-account password must follow the
      same pattern as $SplunkMsiPropertiesPath in the Splunk script: a local, never-committed file
      read at runtime, never hardcoded here and never logged.
#>

param(
    # Audit-only mode: validates every VM and reports current SQL Server instance(s)/version/
    # service status WITHOUT installing/upgrading anything. This is the only mode that currently
    # does anything on a VM with real effect either way - see header comment.
    [switch]$CheckOnly
)

#region ======================= CONFIGURATION =======================

$ScriptBuild = '2026.12.13-2'

# SQL Server version this fleet must be running after this script completes, e.g. '16.0.4165.4'
# for a specific SQL 2022 CU. Leave as $null to run in pure inventory mode (report what's
# installed/running on each instance found, with no compliance judgement) - useful until you know
# what target build you're standardizing on.
[version]$RequiredSqlVersion = $null

# Local paths on the management machine (where this script runs) - NOT YET CONFIGURED. Real
# values are required before -CheckOnly can be dropped; see header comment.
$SqlSetupExePath         = 'C:\SQLServer_Install\setup.exe'               # <-- NOT YET SET
$SqlConfigurationFilePath = 'C:\SQLServer_Install\ConfigurationFile.ini'  # <-- NOT YET SET
$SqlSaPasswordPath       = 'C:\temp\sql_sa_password.txt'                 # <-- never committed, same pattern as Splunk's SplunkMsiPropertiesPath

$VmListPath          = 'C:\temp\vmlist.txt'
$GuestCredentialPath = 'C:\temp\wincred.xml'

# Report output.
$ReportFolder = 'C:\temp'
$script:ReportTimestamp = Get-Date -Format 'yyyyMMdd_HHmmss'
$ReportPath     = Join-Path $ReportFolder ("SQLServerCheckReport_{0}.csv" -f $script:ReportTimestamp)
$ReportHtmlPath = Join-Path $ReportFolder ("SQLServerCheckDashboard_{0}.html" -f $script:ReportTimestamp)

$QuickGuestOpTimeoutSec = 60

# Retry settings for transient vCenter/guest-ops connectivity drops - same rationale and pattern
# as Deploy-SplunkUniversalForwarder.ps1 (a brief vCenter API drop mid-run can otherwise cascade
# into every subsequent VM wrongly failing as "not found").
$VCenterRetryMaxAttempts  = 5
$VCenterRetryDelaySeconds = 15

#endregion ============================================================


#region ======================= LOCAL PREREQUISITES =======================

function Test-LocalPrerequisites {
    $missing = @()

    foreach ($req in @(
        @{ Path = $VmListPath;          Label = 'VM list file' },
        @{ Path = $GuestCredentialPath; Label = 'Guest credential XML' }
    )) {
        if (-not (Test-Path -LiteralPath $req.Path)) {
            $missing += "$($req.Label) not found: $($req.Path)"
        }
    }

    if (-not $CheckOnly.IsPresent) {
        # Real install/upgrade is not yet implemented - see header comment. Fail closed here,
        # before touching any VM, rather than let the run proceed and fail confusingly per-VM.
        $missing += "Real install/upgrade mode is not yet configured in this script. setup.exe (`$SqlSetupExePath`) and ConfigurationFile.ini (`$SqlConfigurationFilePath`) must exist and the install procedure must be implemented for your environment's actual SQL media delivery method (staged folder, share, or ISO mount) before running without -CheckOnly. Run with -CheckOnly for now."
        foreach ($req in @(
            @{ Path = $SqlSetupExePath;          Label = 'SQL Server setup.exe' },
            @{ Path = $SqlConfigurationFilePath; Label = 'SQL Server ConfigurationFile.ini' }
        )) {
            if (-not (Test-Path -LiteralPath $req.Path)) {
                $missing += "$($req.Label) not found: $($req.Path)"
            }
        }
    }

    if (-not (Test-Path -LiteralPath $ReportFolder)) {
        try {
            New-Item -ItemType Directory -Path $ReportFolder -Force -ErrorAction Stop | Out-Null
        } catch {
            $missing += "Report folder '$ReportFolder' does not exist and could not be created: $($_.Exception.Message)"
        }
    }

    if ($missing.Count -gt 0) {
        foreach ($m in $missing) { Write-Host "PREREQUISITE FAILED: $m" -ForegroundColor Red }
        throw "One or more prerequisites are missing. Aborting before touching any VM."
    }
}

#endregion ============================================================


#region ======================= TRANSIENT VCENTER CONNECTIVITY RETRY =======================

# Same pattern as Deploy-SplunkUniversalForwarder.ps1 - message patterns seen live for a vCenter/
# guest-ops connection that briefly dropped mid-run, as opposed to a real, non-retryable failure.
$script:TransientConnectivityPatterns = @(
    'no endpoint listening',
    'underlying connection was closed',
    'unable to connect to the remote server',
    'connection was forcibly closed',
    'the operation has timed out',
    'the remote server returned an error: \(503\)',
    'the remote server returned an error: \(500\)'
)

function Test-IsTransientConnectivityError {
    param([string] $Message)
    if ([string]::IsNullOrWhiteSpace($Message)) { return $false }
    foreach ($pattern in $script:TransientConnectivityPatterns) {
        if ($Message -match $pattern) { return $true }
    }
    return $false
}

function Invoke-WithTransientRetry {
    param(
        [Parameter(Mandatory)] [scriptblock] $ScriptBlock,
        [string] $OperationName = 'operation',
        [int] $MaxAttempts = $VCenterRetryMaxAttempts,
        [int] $DelaySeconds = $VCenterRetryDelaySeconds
    )

    $lastError = $null
    for ($attempt = 1; $attempt -le $MaxAttempts; $attempt++) {
        try {
            return & $ScriptBlock
        } catch {
            $lastError = $_
            $isTransient = Test-IsTransientConnectivityError -Message $_.Exception.Message
            if (-not $isTransient -or $attempt -ge $MaxAttempts) {
                throw $lastError
            }
            Write-Host "  [retry] $OperationName hit a transient connectivity error (attempt $attempt/$MaxAttempts): $($_.Exception.Message)" -ForegroundColor Yellow
            Write-Host "  [retry] Waiting $DelaySeconds sec before retrying..." -ForegroundColor Yellow
            Start-Sleep -Seconds $DelaySeconds
        }
    }
    throw $lastError
}

#endregion ============================================================


#region ======================= GUEST OPERATION HELPER (WITH RETRY) =======================

function Invoke-GuestScriptWithRetry {
    param(
        [Parameter(Mandatory)] $VM,
        [Parameter(Mandatory)] [System.Management.Automation.PSCredential] $GuestCredential,
        [Parameter(Mandatory)] [string] $ScriptText,
        [int] $TimeoutSeconds = 300
    )
    try {
        $result = Invoke-WithTransientRetry -OperationName "Invoke-VMScript on $($VM.Name)" -ScriptBlock {
            Invoke-VMScript -VM $VM -GuestCredential $GuestCredential -ScriptType Powershell `
                -ScriptText $ScriptText -ErrorAction Stop
        }
        [PSCustomObject]@{ Success = $true; ScriptOutput = $result.ScriptOutput; ErrorMessage = $null }
    } catch {
        [PSCustomObject]@{ Success = $false; ScriptOutput = $null; ErrorMessage = $_.Exception.Message }
    }
}

#endregion ============================================================


#region ======================= GUEST-SIDE DETECTION SCRIPT =======================

# Enumerates every SQL Server instance (named or default) via the registry - the standard,
# documented SQL Server registry layout, not something guest tooling needs installed:
#   HKLM:\...\Microsoft SQL Server\Instance Names\SQL  -> one value per instance, data = instance ID
#   HKLM:\...\Microsoft SQL Server\<InstanceID>\Setup  -> Version / PatchLevel / Edition
# Checks both the native and WOW6432Node paths (32-bit SQL on a 64-bit OS registers under the
# redirected path). Also reports guest admin status (SID-based, not token-elevation based - same
# fix as the Splunk script, since IsInRole(Administrator) tests elevation, not membership) for the
# GuestCredentialStatus column.
$Template_SqlDetection = @'
$result = [ordered]@{
    IsAdmin            = $false
    IsAdminError       = $null
    UserName           = $null
    InstanceCount      = 0
    Instances          = @()
    SqlRelatedSoftware = @()
    SqlRelatedServices = @()
}
try {
    $id = [Security.Principal.WindowsIdentity]::GetCurrent()
    $result.UserName = $id.Name
    $adminSid = New-Object Security.Principal.SecurityIdentifier('S-1-5-32-544')
    $result.IsAdmin = [bool]($id.Groups | Where-Object { $_ -eq $adminSid })
} catch {
    $result.IsAdminError = $_.Exception.Message
}

$basePaths = @(
    'HKLM:\SOFTWARE\Microsoft\Microsoft SQL Server\Instance Names\SQL',
    'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Microsoft SQL Server\Instance Names\SQL'
)
$seen = @{}
$instances = @()
foreach ($basePath in $basePaths) {
    if (-not (Test-Path -LiteralPath $basePath)) { continue }
    $key = Get-Item -LiteralPath $basePath
    foreach ($instanceName in $key.GetValueNames()) {
        if ($seen.ContainsKey($instanceName)) { continue }
        $seen[$instanceName] = $true
        $instanceId = $key.GetValue($instanceName)

        $version = $null; $edition = $null; $patchLevel = $null
        foreach ($setupPath in @(
            "HKLM:\SOFTWARE\Microsoft\Microsoft SQL Server\$instanceId\Setup",
            "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Microsoft SQL Server\$instanceId\Setup"
        )) {
            if (Test-Path -LiteralPath $setupPath) {
                $props = Get-ItemProperty -LiteralPath $setupPath -ErrorAction SilentlyContinue
                if ($props.PSObject.Properties['Version'])    { $version    = $props.Version }
                if ($props.PSObject.Properties['PatchLevel']) { $patchLevel = $props.PatchLevel }
                if ($props.PSObject.Properties['Edition'])    { $edition    = $props.Edition }
                break
            }
        }

        $serviceName = if ($instanceName -eq 'MSSQLSERVER') { 'MSSQLSERVER' } else { "MSSQL`$$instanceName" }
        $svc = Get-Service -Name $serviceName -ErrorAction SilentlyContinue

        $instances += [ordered]@{
            InstanceName  = $instanceName
            InstanceId    = $instanceId
            ServiceName   = $serviceName
            ServiceExists = [bool]$svc
            ServiceStatus = if ($svc) { $svc.Status.ToString() } else { $null }
            Version       = if ($patchLevel) { $patchLevel } else { $version }
            Edition       = $edition
        }
    }
}
$result.InstanceCount = $instances.Count
$result.Instances = $instances

# Broader net, not just the Database Engine: anything SQL-related installed on this box, via the
# standard installed-programs (Add/Remove Programs) registry entries - catches SSMS, ODBC Driver
# for SQL Server, SQL Server Native Client, Reporting/Analysis/Integration Services, LocalDB,
# command line utilities, etc., not just a running Database Engine instance.
$sqlSoftware = @()
foreach ($uninstallPath in @(
    'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*',
    'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*'
)) {
    Get-ItemProperty -Path $uninstallPath -ErrorAction SilentlyContinue |
        Where-Object { $_.DisplayName -and $_.DisplayName -match 'SQL' } |
        ForEach-Object {
            $sqlSoftware += [ordered]@{
                DisplayName    = $_.DisplayName
                DisplayVersion = $_.DisplayVersion
                Publisher      = $_.Publisher
            }
        }
}
$result.SqlRelatedSoftware = $sqlSoftware

# Any SQL-named Windows service NOT already accounted for by the Database Engine instance loop
# above (e.g. SQL Server Browser, SQL Server Agent, SQL Writer, SSAS/SSRS/SSIS services) - so a
# service-only footprint is still caught even without a matching installed-programs entry.
$instanceServiceNames = @($instances | ForEach-Object { $_.ServiceName })
$sqlServices = @()
Get-Service -ErrorAction SilentlyContinue |
    Where-Object { ($_.Name -match 'SQL' -or $_.DisplayName -match 'SQL') -and ($instanceServiceNames -notcontains $_.Name) } |
    ForEach-Object {
        $sqlServices += [ordered]@{
            Name        = $_.Name
            DisplayName = $_.DisplayName
            Status      = $_.Status.ToString()
        }
    }
$result.SqlRelatedServices = $sqlServices

[PSCustomObject]$result | ConvertTo-Json -Compress -Depth 5
'@

function Get-VMSqlStatus {
    param(
        [Parameter(Mandatory)] $VM,
        [Parameter(Mandatory)] [System.Management.Automation.PSCredential] $GuestCredential
    )

    $r = Invoke-GuestScriptWithRetry -VM $VM -GuestCredential $GuestCredential -ScriptText $Template_SqlDetection -TimeoutSeconds $QuickGuestOpTimeoutSec

    if (-not $r.Success) {
        return [PSCustomObject]@{ Success = $false; ErrorMessage = $r.ErrorMessage; Status = $null; RawOutput = $r.ScriptOutput }
    }
    if ([string]::IsNullOrWhiteSpace($r.ScriptOutput)) {
        return [PSCustomObject]@{ Success = $false; ErrorMessage = 'Guest script produced no output at all (it may have crashed, hung, or the script text was too large for the guest-ops channel).'; Status = $null; RawOutput = $r.ScriptOutput }
    }
    try {
        $status = $r.ScriptOutput | ConvertFrom-Json -ErrorAction Stop
        [PSCustomObject]@{ Success = $true; ErrorMessage = $null; Status = $status; RawOutput = $r.ScriptOutput }
    } catch {
        [PSCustomObject]@{ Success = $false; ErrorMessage = "Could not parse guest status output: $($_.Exception.Message)"; Status = $null; RawOutput = $r.ScriptOutput }
    }
}

#endregion ============================================================


#region ======================= INSTALL / UPGRADE PROCEDURE (NOT YET IMPLEMENTED) =======================

# Deliberately a stub, not a guess. See header comment for exactly what's needed before this can
# be built for real (confirmed media-delivery method + real config/path values). Returning a
# clear failure here - rather than fabricating a setup.exe invocation that was never tested
# against this environment's actual install media - means a VM is correctly reported as Failed
# with an honest reason instead of silently doing nothing or doing the wrong thing to a database
# server.
function Invoke-SqlInstallProcedure {
    param(
        [Parameter(Mandatory)] $VM,
        [Parameter(Mandatory)] [System.Management.Automation.PSCredential] $GuestCredential,
        [Parameter(Mandatory)] [string] $InstanceName
    )
    return [PSCustomObject]@{
        Success       = $false
        FailureReason = 'SQL Server install/upgrade is not yet implemented in this script - see the header comment for what is needed to enable it. Run with -CheckOnly for now.'
    }
}

#endregion ============================================================


#region ======================= HTML DASHBOARD =======================

function ConvertTo-HtmlSafe {
    param([string]$Text)
    if ([string]::IsNullOrEmpty($Text)) { return '' }
    return $Text.Replace('&', '&amp;').Replace('<', '&lt;').Replace('>', '&gt;').Replace('"', '&quot;').Replace("'", '&#39;')
}

# Same visual language as Deploy-SplunkUniversalForwarder.ps1 (green gradient header, KPI cards,
# colored status badges) so reports across this repo look consistent, with an added Instance Name
# column since a VM can have more than one SQL Server instance (Splunk only ever has one agent).
function Build-SqlDashboardHtml {
    param(
        [Parameter(Mandatory)] [System.Collections.IEnumerable] $Results,
        [Parameter(Mandatory)] [hashtable] $Summary,
        [string] $RequiredVersion,
        [Parameter(Mandatory)] [string] $ScriptBuild,
        [bool] $CheckOnly
    )

    $css = @'
  :root{--ink:#1F2933;--line:#E3E8EF;--muted:#6B7683;--bg:#F4F6F9;}
  *{box-sizing:border-box;}
  body{margin:0;background:var(--bg);color:var(--ink);
       font-family:-apple-system,"Segoe UI",Roboto,Helvetica,Arial,sans-serif;line-height:1.45;}
  .wrap{max-width:1280px;margin:0 auto;padding:28px;}
  header.hero{background:linear-gradient(135deg,#0B2A1B 0%,#146339 60%,#1FA85C 100%);color:#fff;
       border-radius:14px;padding:34px 40px;box-shadow:0 10px 30px rgba(0,0,0,.25);}
  .report-h1{font-size:32px;font-weight:800;letter-spacing:.4px;margin:0;line-height:1.15;}
  .report-sub{font-size:16px;font-weight:600;margin:10px 0 0;color:#CFEFD9;}
  .mode-badge{display:inline-block;margin-top:14px;padding:5px 14px;border-radius:20px;
       font-size:12px;font-weight:800;letter-spacing:.5px;text-transform:uppercase;background:#fff;color:#146339;}
  .kpi{display:grid;grid-template-columns:repeat(8,1fr);gap:14px;margin:22px 0 10px;}
  .kpi-card{position:relative;background:#fff;border:1px solid var(--line);border-radius:12px;
       padding:16px 14px 14px;overflow:hidden;box-shadow:0 2px 6px rgba(31,41,51,.04);
       display:flex;flex-direction:column;}
  .kpi-accent{position:absolute;top:0;left:0;right:0;height:5px;}
  .kpi-label{font-size:11px;font-weight:700;text-transform:uppercase;letter-spacing:.5px;color:var(--muted);
       min-height:28px;line-height:14px;}
  .kpi-value{font-size:30px;font-weight:800;margin-top:6px;}
  .panel{background:#fff;border:1px solid var(--line);border-radius:12px;padding:20px 22px;margin-top:18px;
       box-shadow:0 2px 6px rgba(31,41,51,.04);}
  h2{font-size:15px;text-transform:uppercase;letter-spacing:.7px;margin:0 0 16px;color:#334155;}
  table.ex-table{width:100%;border-collapse:collapse;font-size:12.5px;}
  .ex-table th{background:#0F2A43;color:#fff;text-align:left;padding:9px 10px;font-weight:600;white-space:nowrap;}
  .ex-table td{padding:8px 10px;border-bottom:1px solid var(--line);}
  .ex-table tr:nth-child(even){background:#FAFBFD;}
  .badge{display:inline-block;width:120px;text-align:center;padding:4px 0;border-radius:4px;font-size:11.5px;font-weight:700;color:#fff;white-space:nowrap;}
  .badge.b-green{background:#1F8A4C;} .badge.b-red{background:#C0392B;} .badge.b-amber{background:#C77700;} .badge.b-grey{background:#6B7683;}
  .notes-cell{color:var(--muted);font-size:11.5px;max-width:260px;}
  footer{margin-top:24px;font-size:12px;color:var(--muted);}
  @media (max-width:1100px){.kpi{grid-template-columns:repeat(4,1fr);}}
  @media (max-width:640px){.kpi{grid-template-columns:repeat(2,1fr);}}
'@

    function Get-KpiCard($label, $value, $color) {
        return "  <div class=`"kpi-card`"><div class=`"kpi-accent`" style=`"background:$color`"></div><div class=`"kpi-label`">$(ConvertTo-HtmlSafe $label)</div><div class=`"kpi-value`" style=`"color:$color`">$value</div></div>`n"
    }

    $kpi = ''
    $kpi += Get-KpiCard 'Total VMs' $Summary['Total VMs'] '#1D4E79'
    $kpi += Get-KpiCard 'SQL Components Found' $Summary['SQL Components Found'] '#1D4E79'
    $kpi += Get-KpiCard 'Already Compliant / Running' $Summary['Already Compliant'] '#1F8A4C'
    $kpi += Get-KpiCard 'Not Installed' $Summary['Not Installed'] '#6B7683'
    $kpi += Get-KpiCard 'Needs Attention' $Summary['Needs Attention'] '#C77700'
    $kpi += Get-KpiCard 'Manual Review' $Summary['Manual Review'] '#C77700'
    $kpi += Get-KpiCard 'Failed' $Summary['Failed'] '#C0392B'

    function Get-StatusBadgeClass($row) {
        if ($row.Action -eq 'Failed') { return 'b-red' }
        if ($row.Action -eq 'Manual Review') { return 'b-amber' }
        if ($row.Action -eq 'Needs Attention') { return 'b-amber' }
        if ($row.Result -like 'Check Only*') { return 'b-grey' }
        if ($row.Action -eq 'Not Installed') { return 'b-grey' }
        return 'b-green'
    }

    $rows = ''
    foreach ($r in $Results) {
        $badgeClass = Get-StatusBadgeClass $r
        $notes = if ($r.FailureReason) { $r.FailureReason } else { $r.Notes }
        $rows += "          <tr>`n" +
            "            <td>$(ConvertTo-HtmlSafe $r.VMName)</td>`n" +
            "            <td>$(ConvertTo-HtmlSafe $r.InstanceName)</td>`n" +
            "            <td>$(ConvertTo-HtmlSafe $r.PowerState)</td>`n" +
            "            <td><span class=`"badge $badgeClass`">$(ConvertTo-HtmlSafe $r.Action)</span></td>`n" +
            "            <td>$(ConvertTo-HtmlSafe $r.Result)</td>`n" +
            "            <td>$(ConvertTo-HtmlSafe $r.PreviousVersion)</td>`n" +
            "            <td>$(ConvertTo-HtmlSafe $r.FinalVersion)</td>`n" +
            "            <td>$(ConvertTo-HtmlSafe $r.ServiceStatus)</td>`n" +
            "            <td class=`"notes-cell`">$(ConvertTo-HtmlSafe $notes)</td>`n" +
            "            <td>$(ConvertTo-HtmlSafe $r.Duration)</td>`n" +
            "          </tr>`n"
    }

    $modeBadge = if ($CheckOnly) { '<div class="mode-badge">CHECK ONLY - NO CHANGES MADE</div>' } else { '' }
    $subText = if ($RequiredVersion) { "Required version: $(ConvertTo-HtmlSafe $RequiredVersion)" } else { 'Inventory mode - no required version configured' }

    return @"
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>SQL Server Check Dashboard</title>
<style>
$css
</style>
</head>
<body>
<div class="wrap">

  <header class="hero">
    <h1 class="report-h1">SQL Server Deployment Check</h1>
    <p class="report-sub">$subText</p>
    $modeBadge
  </header>

  <div class="kpi">
$kpi  </div>

  <div class="panel">
    <h2>Per-VM / Per-Instance Results</h2>
    <div style="overflow-x:auto;">
    <table class="ex-table">
      <thead>
        <tr>
          <th>VM Name</th><th>Instance Name</th><th>Power State</th><th>Action</th><th>Result</th>
          <th>Previous Version</th><th>Final Version</th><th>Service Status</th>
          <th>Notes / Failure Reason</th><th>Duration</th>
        </tr>
      </thead>
      <tbody>
$rows      </tbody>
    </table>
    </div>
  </div>

  <footer>
    Generated by Deploy-SQLServer.ps1 (build $ScriptBuild). Install/upgrade is not yet implemented
    in this script - see the header comment. This run only checked and reported current state.
  </footer>

</div>
</body>
</html>
"@
}

#endregion ============================================================


#region ======================= MAIN =======================

Write-Host "ScriptBuild: $ScriptBuild" -ForegroundColor Magenta
Write-Host "`n=== SQL Server Deployment Check ===" -ForegroundColor Cyan
if ($RequiredSqlVersion) { Write-Host "Required version: $RequiredSqlVersion`n" } else { Write-Host "Inventory mode - no required version configured.`n" }

Test-LocalPrerequisites

if (-not $global:DefaultVIServer -or -not $global:DefaultVIServer.IsConnected) {
    throw "No active vCenter connection found. Connect with Connect-VIServer before running this script."
}

$guestCred = Import-Clixml -Path $GuestCredentialPath
$vmNames = Get-Content -Path $VmListPath |
    ForEach-Object { $_.Trim() } |
    Where-Object { $_ -ne '' -and -not $_.StartsWith('#') } |
    Select-Object -Unique

if ($vmNames.Count -eq 0) {
    throw "VM list at $VmListPath contains no VM names."
}

$results = New-Object System.Collections.Generic.List[object]

foreach ($vmName in $vmNames) {

    Write-Host "`n--- $vmName ---" -ForegroundColor Cyan
    $startTime = Get-Date
    $baseRow = [ordered]@{
        VMName               = $vmName
        PowerState           = $null
        VMwareToolsStatus    = $null
        GuestCredentialStatus = $null
    }
    $instanceRows = @()
    $failureReason = $null

    try {
        $vmMatches = @(Invoke-WithTransientRetry -OperationName "Get-VM for $vmName" -ScriptBlock {
            @(Get-VM -Name $vmName -ErrorAction Stop)
        })
        if ($vmMatches.Count -eq 0) { throw "VM '$vmName' was not found in vCenter." }
        if ($vmMatches.Count -gt 1) { throw "VM name '$vmName' is ambiguous ($($vmMatches.Count) matches) - skipping for safety." }
        $vm = $vmMatches[0]

        $baseRow.PowerState = $vm.PowerState.ToString()
        if ($vm.PowerState -ne 'PoweredOn') { throw "VM is not powered on (state: $($vm.PowerState))." }

        $toolsStatus  = $vm.ExtensionData.Guest.ToolsStatus
        $toolsRunning = $vm.ExtensionData.Guest.ToolsRunningStatus
        $baseRow.VMwareToolsStatus = "$toolsStatus / $toolsRunning"
        if ($toolsRunning -ne 'guestToolsRunning') { throw "VMware Tools is not running (status: $toolsStatus / $toolsRunning)." }

        if ($vm.ExtensionData.Guest.GuestFamily -ne 'windowsGuest') {
            throw "Guest OS is not Windows (family: $($vm.ExtensionData.Guest.GuestFamily))."
        }

        $detect = Get-VMSqlStatus -VM $vm -GuestCredential $guestCred
        if (-not $detect.Success) {
            $baseRow.GuestCredentialStatus = 'Invalid'
            Write-Host "  [diag] Raw guest output: '$($detect.RawOutput)'" -ForegroundColor DarkGray
            throw "Guest credential validation / detection failed: $($detect.ErrorMessage)"
        }
        $status = $detect.Status
        $baseRow.GuestCredentialStatus = if ($status.IsAdmin) { 'Valid (Administrator)' } else { 'Valid (NOT Administrator)' }
        Write-Host "  [diag] Guest user: $($status.UserName)" -ForegroundColor DarkGray

        # "Anything SQL-related" - not just a running Database Engine instance: also count
        # installed SQL-related software (SSMS, ODBC driver, SSRS/SSAS/SSIS, etc.) and any
        # SQL-named service not already tied to a Database Engine instance above. Wrapped in
        # @() before .Count - a single JSON match can deserialize as one bare object instead of
        # a 1-element array (the same PS/JSON collapse quirk documented elsewhere in this repo).
        $sqlSoftwareFound = @($status.SqlRelatedSoftware)
        $sqlServicesFound = @($status.SqlRelatedServices)
        $anyFound = ($status.InstanceCount -gt 0) -or ($sqlSoftwareFound.Count -gt 0) -or ($sqlServicesFound.Count -gt 0)

        if (-not $anyFound) {
            $action = if ($CheckOnly) { 'Would Install' } else { 'Not Installed' }
            $instanceRows += [PSCustomObject](@{} + $baseRow + [ordered]@{
                InstanceName    = '(none)'
                ServiceStatus   = $null
                PreviousVersion = 'None'
                FinalVersion    = ''
                Action          = $action
                Result          = if ($CheckOnly) { "Check Only - $action" } else { 'Not Installed' }
                Notes           = 'Nothing SQL-related found on this VM (no Database Engine instance, installed software, or SQL-named service).'
                FailureReason   = ''
            })
        } else {
            foreach ($inst in $status.Instances) {
                $notes = ''
                $installedVersion = $null
                if ($inst.Version) { try { $installedVersion = [version]$inst.Version } catch {} }

                if ($inst.Version -and -not $installedVersion) {
                    $action = 'Manual Review'
                    $result = 'Could Not Determine Version - Manual Review'
                    $notes = "Installed version string '$($inst.Version)' could not be parsed."
                } elseif ($RequiredSqlVersion -and $installedVersion -gt $RequiredSqlVersion) {
                    $action = 'Manual Review'
                    $result = 'Newer Version Detected - Manual Review'
                    $notes = "Installed version $($inst.Version) is NEWER than required $RequiredSqlVersion - not downgrading."
                } elseif ($RequiredSqlVersion -and $installedVersion -lt $RequiredSqlVersion) {
                    $action = if ($CheckOnly) { 'Would Upgrade' } else { 'Upgraded' }
                    $result = if ($CheckOnly) { "Check Only - $action" } else { 'Upgrade Not Available' }
                    $notes = "Older version detected (installed: $($inst.Version), required: $RequiredSqlVersion)."
                    if (-not $CheckOnly) {
                        $proc = Invoke-SqlInstallProcedure -VM $vm -GuestCredential $guestCred -InstanceName $inst.InstanceName
                        if (-not $proc.Success) {
                            $action = 'Failed'
                            $result = 'Failed'
                            $notes = $proc.FailureReason
                        }
                    }
                } elseif ($inst.ServiceStatus -ne 'Running') {
                    $action = 'Needs Attention'
                    $result = 'Service Not Running'
                    $notes = "Service '$($inst.ServiceName)' status is '$($inst.ServiceStatus)', not Running."
                } else {
                    $action = 'Skipped'
                    $result = if ($RequiredSqlVersion) { 'Already Compliant' } else { 'Detected - Running' }
                }

                $instanceRows += [PSCustomObject](@{} + $baseRow + [ordered]@{
                    InstanceName    = $inst.InstanceName
                    ServiceStatus   = $inst.ServiceStatus
                    PreviousVersion = if ($inst.Version) { "$($inst.Version)$(if ($inst.Edition) { " ($($inst.Edition))" })" } else { 'Unknown' }
                    FinalVersion    = if ($inst.Version) { "$($inst.Version)$(if ($inst.Edition) { " ($($inst.Edition))" })" } else { '' }
                    Action          = $action
                    Result          = $result
                    Notes           = $notes
                    FailureReason   = ''
                })
            }

            # Other SQL-related software found (SSMS, ODBC driver, SSRS/SSAS/SSIS, LocalDB, etc.) -
            # informational, not subject to the version-compliance logic above since it isn't the
            # Database Engine.
            foreach ($sw in $sqlSoftwareFound) {
                $instanceRows += [PSCustomObject](@{} + $baseRow + [ordered]@{
                    InstanceName    = $sw.DisplayName
                    ServiceStatus   = $null
                    PreviousVersion = $sw.DisplayVersion
                    FinalVersion    = $sw.DisplayVersion
                    Action          = 'Detected'
                    Result          = 'SQL-Related Software Found'
                    Notes           = if ($sw.Publisher) { "Publisher: $($sw.Publisher)" } else { '' }
                    FailureReason   = ''
                })
            }

            # SQL-named services not already covered by a Database Engine instance row above
            # (e.g. SQL Server Browser, SQL Server Agent, SSAS/SSRS/SSIS services).
            foreach ($svc in $sqlServicesFound) {
                $instanceRows += [PSCustomObject](@{} + $baseRow + [ordered]@{
                    InstanceName    = $svc.DisplayName
                    ServiceStatus   = $svc.Status
                    PreviousVersion = ''
                    FinalVersion    = ''
                    Action          = 'Detected'
                    Result          = 'SQL-Related Service Found'
                    Notes           = "Service name: $($svc.Name)"
                    FailureReason   = ''
                })
            }
        }

    } catch {
        $failureReason = $_.Exception.Message
        $instanceRows = @([PSCustomObject](@{} + $baseRow + [ordered]@{
            InstanceName    = '(none)'
            ServiceStatus   = $null
            PreviousVersion = 'None'
            FinalVersion    = ''
            Action          = 'Failed'
            Result          = 'Failed'
            Notes           = ''
            FailureReason   = $failureReason
        }))
    }

    $endTime = Get-Date
    $duration = ($endTime - $startTime).ToString('hh\:mm\:ss')
    foreach ($row in $instanceRows) {
        $row | Add-Member -NotePropertyName StartTime -NotePropertyValue $startTime
        $row | Add-Member -NotePropertyName EndTime   -NotePropertyValue $endTime
        $row | Add-Member -NotePropertyName Duration  -NotePropertyValue $duration
        $results.Add($row)

        $color = switch ($row.Action) {
            'Failed'          { 'Red' }
            'Manual Review'   { 'Yellow' }
            'Needs Attention' { 'Yellow' }
            'Skipped'         { 'DarkGray' }
            'Not Installed'   { 'DarkGray' }
            default           { 'Green' }
        }
        Write-Host "  [$($row.InstanceName)] Result: $($row.Result)  |  Action: $($row.Action)  |  Version: $($row.PreviousVersion)" -ForegroundColor $color
        if ($row.Notes) { Write-Host "  Notes: $($row.Notes)" -ForegroundColor Yellow }
        if ($row.FailureReason) { Write-Host "  Reason: $($row.FailureReason)" -ForegroundColor Red }
    }
}

$results | Export-Csv -Path $ReportPath -NoTypeInformation -Encoding UTF8
Write-Host "`nReport written to: $ReportPath" -ForegroundColor Cyan

# Plain loop counters, not "(Where-Object {...}).Count" - a single matching object in Windows
# PowerShell 5.1 returns .Count = $null instead of 1 (same bug class documented in this repo for
# VMware_Weekly_HealthCheck.ps1 and hit live in Deploy-SplunkUniversalForwarder.ps1).
$totalVMs = 0; $instancesFound = 0; $compliantCount = 0; $notInstalledCount = 0
$needsAttentionCount = 0; $manualReviewCount = 0; $failedCount = 0
$seenVMs = @{}
foreach ($r in $results) {
    if (-not $seenVMs.ContainsKey($r.VMName)) { $seenVMs[$r.VMName] = $true; $totalVMs++ }
    if ($r.InstanceName -ne '(none)') { $instancesFound++ }
    switch ($r.Action) {
        'Skipped'         { $compliantCount++ }
        'Not Installed'   { $notInstalledCount++ }
        'Needs Attention' { $needsAttentionCount++ }
        'Manual Review'   { $manualReviewCount++ }
        'Failed'          { $failedCount++ }
    }
    if ($r.Result -like 'Check Only - Would Install*' -or $r.Action -eq 'Would Install') { $notInstalledCount++ }
}

$summary = [ordered]@{
    'Total VMs'          = $totalVMs
    'SQL Components Found'    = $instancesFound
    'Already Compliant'  = $compliantCount
    'Not Installed'      = $notInstalledCount
    'Needs Attention'    = $needsAttentionCount
    'Manual Review'      = $manualReviewCount
    'Failed'             = $failedCount
}

Write-Host "`n=== Summary ===" -ForegroundColor Cyan
foreach ($key in $summary.Keys) {
    Write-Host ("{0,-20}: {1}" -f $key, $summary[$key])
}

try {
    $reqVerText = if ($RequiredSqlVersion) { $RequiredSqlVersion.ToString() } else { $null }
    $dashboardHtml = Build-SqlDashboardHtml -Results $results -Summary $summary `
        -RequiredVersion $reqVerText -ScriptBuild $ScriptBuild -CheckOnly:$CheckOnly.IsPresent
    [System.IO.File]::WriteAllText($ReportHtmlPath, $dashboardHtml, (New-Object System.Text.UTF8Encoding($false)))
    Write-Host "Dashboard written to: $ReportHtmlPath" -ForegroundColor Cyan
} catch {
    Write-Host "Could not write HTML dashboard: $($_.Exception.Message)" -ForegroundColor Yellow
}

#endregion ============================================================
