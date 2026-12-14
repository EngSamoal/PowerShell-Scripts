<#
    Deploy-SQLServer.ps1

    Checks whether SQL Server (the Database Engine itself - not SSMS, ODBC drivers, or other
    SQL-related tooling) is installed on a list of Windows VMs in vCenter, using PowerCLI Guest
    Operations (VMware Tools) exclusively - no WinRM, same approach as
    Deploy-SplunkUniversalForwarder.ps1 in this repo, and the same dashboard style.

    This is a pure installed/not-installed check - no service running/stopped check, no version
    compliance check, no install/upgrade capability at all. It always runs in check-only mode
    (there is no switch for it, because there is no other mode). The build number of each
    Database Engine instance found is reported informationally (not compared against anything).

    Prerequisites:
      - Already connected to the target vCenter via Connect-VIServer before running this script.
      - VMware Tools running in every target guest, with a local-administrator guest account
        credential exported to $GuestCredentialPath via Export-Clixml (same wincred.xml used by
        the Splunk deploy script).
      - vmlist.txt with one VM name per line (same file/format as the Splunk deploy script).

    Detection: SQL Server Database Engine instance(s) (named or default, no assumption of exactly
    one) via the standard registry instance-names key. A VM is reported "Not Installed" only when
    no Database Engine instance is found at all.
#>

#region ======================= CONFIGURATION =======================

$ScriptBuild = '2026.12.14-6'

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

# Pure existence check for the SQL Server Database Engine ONLY (not SSMS, ODBC drivers, or other
# SQL-related tooling) - no service running/stopped state is read or evaluated. For each Database
# Engine instance found (named or default, both native and WOW6432Node registry paths, for 32-bit
# SQL on a 64-bit OS), also reads its build number (Setup\PatchLevel, falling back to
# Setup\Version) and Edition informationally - these are reported, not compared against anything.
# The main script turns the raw build number into a readable "SQL Server <year> (<build>) -
# <edition>" string (e.g. what SELECT @@VERSION shows), since the bare dotted-quad number alone
# isn't self-explanatory. Also reports guest admin status (SID-based, not token-elevation based)
# for diagnostics.
$Template_SqlDetection = @'
$result = [ordered]@{
    IsAdmin           = $false
    IsAdminError      = $null
    UserName          = $null
    DbEngineInstances = @()
}
try {
    $id = [Security.Principal.WindowsIdentity]::GetCurrent()
    $result.UserName = $id.Name
    $adminSid = New-Object Security.Principal.SecurityIdentifier('S-1-5-32-544')
    $result.IsAdmin = [bool]($id.Groups | Where-Object { $_ -eq $adminSid })
} catch {
    $result.IsAdminError = $_.Exception.Message
}

$seen = @{}
$instances = @()
foreach ($basePath in @(
    'HKLM:\SOFTWARE\Microsoft\Microsoft SQL Server\Instance Names\SQL',
    'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Microsoft SQL Server\Instance Names\SQL'
)) {
    if (-not (Test-Path -LiteralPath $basePath)) { continue }
    $key = Get-Item -LiteralPath $basePath
    foreach ($instanceName in $key.GetValueNames()) {
        if ($seen.ContainsKey($instanceName)) { continue }
        $seen[$instanceName] = $true
        $instanceId = $key.GetValue($instanceName)

        $buildNumber = $null; $edition = $null
        foreach ($setupPath in @(
            "HKLM:\SOFTWARE\Microsoft\Microsoft SQL Server\$instanceId\Setup",
            "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Microsoft SQL Server\$instanceId\Setup"
        )) {
            if (Test-Path -LiteralPath $setupPath) {
                $props = Get-ItemProperty -LiteralPath $setupPath -ErrorAction SilentlyContinue
                if ($props.PSObject.Properties['PatchLevel']) { $buildNumber = $props.PatchLevel }
                elseif ($props.PSObject.Properties['Version']) { $buildNumber = $props.Version }
                if ($props.PSObject.Properties['Edition']) { $edition = $props.Edition }
                break
            }
        }

        $instances += [ordered]@{ InstanceName = $instanceName; BuildNumber = $buildNumber; Edition = $edition }
    }
}
$result.DbEngineInstances = $instances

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

# Maps a SQL Server build's major version number to its marketing/product year - Microsoft's own
# documented mapping (not a guess), used to turn a bare build number like "16.0.1000.6" into
# something readable like "SQL Server 2022 (16.0.1000.6) - Enterprise Evaluation Edition", similar
# to what SELECT @@VERSION shows.
$script:SqlProductYearByMajorVersion = @{
    '8'    = 'Microsoft SQL Server 2000'
    '9'    = 'Microsoft SQL Server 2005'
    '10'   = 'Microsoft SQL Server 2008'
    '10.5' = 'Microsoft SQL Server 2008 R2'
    '11'   = 'Microsoft SQL Server 2012'
    '12'   = 'Microsoft SQL Server 2014'
    '13'   = 'Microsoft SQL Server 2016'
    '14'   = 'Microsoft SQL Server 2017'
    '15'   = 'Microsoft SQL Server 2019'
    '16'   = 'Microsoft SQL Server 2022'
    '17'   = 'Microsoft SQL Server 2025'
}

# Deliberately does NOT include a release-level qualifier like "(RTM)" or "(CU12)" - that needs an
# exact build-number-to-release-level lookup table that Microsoft doesn't publish in one
# authoritative place, and guessing at it would risk showing a wrong release level. The build
# number shown is exact and verifiable from the registry; the release level is not included rather
# than risk being inaccurate.
function Get-SqlVersionDisplay {
    param([string] $BuildNumber, [string] $Edition)

    if ([string]::IsNullOrWhiteSpace($BuildNumber)) { return 'Unknown' }

    $parts = $BuildNumber -split '\.'
    $productName = $null
    if ($parts.Count -ge 2) {
        $majorMinor = "$($parts[0]).$($parts[1])"
        if ($script:SqlProductYearByMajorVersion.ContainsKey($majorMinor)) {
            $productName = $script:SqlProductYearByMajorVersion[$majorMinor]
        }
    }
    if (-not $productName -and $parts.Count -ge 1 -and $script:SqlProductYearByMajorVersion.ContainsKey($parts[0])) {
        $productName = $script:SqlProductYearByMajorVersion[$parts[0]]
    }
    if (-not $productName) { $productName = 'Microsoft SQL Server' }

    $display = $productName
    if ($Edition) { $display += " - $Edition" }
    $display += " ($BuildNumber)"
    return $display
}

#endregion ============================================================


#region ======================= HTML DASHBOARD =======================

function ConvertTo-HtmlSafe {
    param([string]$Text)
    if ([string]::IsNullOrEmpty($Text)) { return '' }
    return $Text.Replace('&', '&amp;').Replace('<', '&lt;').Replace('>', '&gt;').Replace('"', '&quot;').Replace("'", '&#39;')
}

# Same visual language/layout approach as Deploy-SplunkUniversalForwarder.ps1 (gradient header,
# KPI cards, colored badges), with a "burning gold" header per request and two tables: the main
# installed/not-installed results, and a separate one for VMs that could not be checked at all.
function Build-SqlDashboardHtml {
    param(
        [Parameter(Mandatory)] [System.Collections.IEnumerable] $Results,
        [Parameter(Mandatory)] [System.Collections.IEnumerable] $FailedChecks,
        [Parameter(Mandatory)] [hashtable] $Summary,
        [Parameter(Mandatory)] [string] $ScriptBuild
    )

    $css = @'
  :root{--ink:#1F2933;--line:#E3E8EF;--muted:#6B7683;--bg:#F4F6F9;}
  *{box-sizing:border-box;}
  body{margin:0;background:var(--bg);color:var(--ink);
       font-family:-apple-system,"Segoe UI",Roboto,Helvetica,Arial,sans-serif;line-height:1.45;}
  .wrap{max-width:1280px;margin:0 auto;padding:28px;}
  header.hero{background:linear-gradient(135deg,#1A0E02 0%,#8A5600 55%,#FFC93C 100%);color:#fff;
       border-radius:14px;padding:34px 40px;box-shadow:0 10px 30px rgba(0,0,0,.25);}
  .report-h1{font-size:32px;font-weight:800;letter-spacing:.4px;margin:0;line-height:1.15;}
  .report-sub{font-size:16px;font-weight:600;margin:10px 0 0;color:#FFE9B8;}
  .mode-badge{display:inline-block;margin-top:14px;padding:5px 14px;border-radius:20px;
       font-size:12px;font-weight:800;letter-spacing:.5px;text-transform:uppercase;background:#fff;color:#8A5600;}
  .kpi{display:grid;grid-template-columns:repeat(4,1fr);gap:14px;margin:22px 0 10px;width:100%;}
  .kpi-card{position:relative;background:#fff;border:1px solid var(--line);border-radius:12px;
       padding:16px 14px 14px;overflow:hidden;box-shadow:0 2px 6px rgba(31,41,51,.04);
       display:flex;flex-direction:column;}
  .kpi-accent{position:absolute;top:0;left:0;right:0;height:5px;}
  .kpi-label{font-size:11px;font-weight:700;text-transform:uppercase;letter-spacing:.5px;color:var(--muted);
       white-space:nowrap;overflow:hidden;text-overflow:ellipsis;}
  .kpi-value{font-size:30px;font-weight:800;margin-top:6px;}
  .panel{background:#fff;border:1px solid var(--line);border-radius:12px;padding:20px 22px;margin-top:18px;
       box-shadow:0 2px 6px rgba(31,41,51,.04);}
  h2{font-size:15px;text-transform:uppercase;letter-spacing:.7px;margin:0 0 16px;color:#334155;}
  table.ex-table{width:100%;border-collapse:collapse;font-size:12.5px;}
  .ex-table th{background:#0F2A43;color:#fff;text-align:left;padding:9px 10px;font-weight:600;white-space:nowrap;}
  .ex-table td{padding:8px 10px;border-bottom:1px solid var(--line);white-space:nowrap;}
  .ex-table tr:nth-child(even){background:#FAFBFD;}
  .badge{display:inline-block;width:120px;text-align:center;padding:4px 0;border-radius:4px;font-size:11.5px;font-weight:700;color:#fff;white-space:nowrap;}
  .badge.b-green{background:#1F8A4C;} .badge.b-grey{background:#6B7683;} .badge.b-red{background:#C0392B;}
  .reason-cell{color:var(--muted);font-size:11.5px;white-space:normal;max-width:600px;}
  .filter-bar{display:flex;align-items:center;gap:10px;margin-bottom:14px;flex-wrap:wrap;}
  .filter-bar input[type="text"]{flex:1;min-width:220px;padding:8px 12px;border:1px solid var(--line);
       border-radius:8px;font-size:13px;}
  .filter-bar select{padding:8px 12px;border:1px solid var(--line);border-radius:8px;font-size:13px;background:#fff;}
  .filter-count{font-size:12px;color:var(--muted);white-space:nowrap;}
  footer{margin-top:24px;font-size:12px;color:var(--muted);}
  @media (max-width:1100px){.kpi{grid-template-columns:repeat(2,1fr);}}
'@

    function Get-KpiCard($label, $value, $color) {
        return "  <div class=`"kpi-card`"><div class=`"kpi-accent`" style=`"background:$color`"></div><div class=`"kpi-label`">$(ConvertTo-HtmlSafe $label)</div><div class=`"kpi-value`" style=`"color:$color`">$value</div></div>`n"
    }

    $kpi = ''
    $kpi += Get-KpiCard 'Total VMs' $Summary['Total VMs'] '#8A5600'
    $kpi += Get-KpiCard 'Installed' $Summary['Installed'] '#1F8A4C'
    $kpi += Get-KpiCard 'Not Installed' $Summary['Not Installed'] '#6B7683'
    $kpi += Get-KpiCard 'Failed to Check' $Summary['Failed to Check'] '#C0392B'

    $rows = ''
    foreach ($r in $Results) {
        $badgeClass = if ($r.Result -eq 'Installed') { 'b-green' } else { 'b-grey' }
        $rows += "          <tr>`n" +
            "            <td>$(ConvertTo-HtmlSafe $r.VMName)</td>`n" +
            "            <td>$(ConvertTo-HtmlSafe $r.SqlServer)</td>`n" +
            "            <td><span class=`"badge $badgeClass`">$(ConvertTo-HtmlSafe $r.Result)</span></td>`n" +
            "            <td>$(ConvertTo-HtmlSafe $r.Duration)</td>`n" +
            "          </tr>`n"
    }

    $failedRows = ''
    foreach ($f in $FailedChecks) {
        $failedRows += "          <tr>`n" +
            "            <td>$(ConvertTo-HtmlSafe $f.VMName)</td>`n" +
            "            <td class=`"reason-cell`">$(ConvertTo-HtmlSafe $f.Reason)</td>`n" +
            "          </tr>`n"
    }
    $failedSection = if ($FailedChecks.Count -gt 0) {
        @"
  <div class="panel">
    <h2>VMs That Failed to Check</h2>
    <div style="overflow-x:auto;">
    <table class="ex-table">
      <thead><tr><th>VM Name</th><th>Reason</th></tr></thead>
      <tbody>
$failedRows      </tbody>
    </table>
    </div>
  </div>
"@
    } else { '' }

    return @"
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>SQL Installation Check</title>
<style>
$css
</style>
</head>
<body>
<div class="wrap">

  <header class="hero">
    <h1 class="report-h1">SQL Installation Check</h1>
    <p class="report-sub">Checks whether SQL Server is installed on each VM</p>
    <div class="mode-badge">CHECK ONLY - NO CHANGES MADE</div>
  </header>

  <div class="kpi">
$kpi  </div>

  <div class="panel">
    <h2>Per-VM Results</h2>
    <div class="filter-bar">
      <input type="text" id="filterText" placeholder="Filter by VM or SQL Server...">
      <select id="filterResult">
        <option value="">All Results</option>
        <option value="Installed">Installed</option>
        <option value="Not Installed">Not Installed</option>
      </select>
      <span id="filterCount" class="filter-count"></span>
    </div>
    <div style="overflow-x:auto;">
    <table class="ex-table" id="resultsTable">
      <thead>
        <tr><th>VM Name</th><th>SQL Server</th><th>Result</th><th>Duration</th></tr>
      </thead>
      <tbody>
$rows      </tbody>
    </table>
    </div>
  </div>

  <script>
    (function() {
      var textInput = document.getElementById('filterText');
      var resultSelect = document.getElementById('filterResult');
      var countEl = document.getElementById('filterCount');
      var rows = document.querySelectorAll('#resultsTable tbody tr');

      function applyFilter() {
        var text = textInput.value.trim().toLowerCase();
        var result = resultSelect.value;
        var shown = 0;
        rows.forEach(function(row) {
          var vmName = row.cells[0].textContent.toLowerCase();
          var sqlServer = row.cells[1].textContent.toLowerCase();
          var rowResult = row.cells[2].textContent.trim();
          var matchesText = !text || vmName.indexOf(text) !== -1 || sqlServer.indexOf(text) !== -1;
          var matchesResult = !result || rowResult === result;
          var visible = matchesText && matchesResult;
          row.style.display = visible ? '' : 'none';
          if (visible) { shown++; }
        });
        countEl.textContent = 'Showing ' + shown + ' of ' + rows.length + ' rows';
      }

      textInput.addEventListener('input', applyFilter);
      resultSelect.addEventListener('change', applyFilter);
      applyFilter();
    })();
  </script>

$failedSection
  <footer>
    Generated by Deploy-SQLServer.ps1 (build $ScriptBuild). Checks the SQL Server Database Engine
    only (not SSMS or other SQL-related tooling) - Installed/Not Installed, build number shown
    informationally. No service status or version compliance is checked, and nothing is ever
    installed by this script.
  </footer>

</div>
</body>
</html>
"@
}

#endregion ============================================================


#region ======================= MAIN =======================

Write-Host "ScriptBuild: $ScriptBuild" -ForegroundColor Magenta
Write-Host "`n=== SQL Installation Check ===" -ForegroundColor Cyan
Write-Host "Checking whether anything SQL-related is installed on each VM (no service/version checks, no changes made).`n"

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
$failedChecks = New-Object System.Collections.Generic.List[object]

foreach ($vmName in $vmNames) {

    Write-Host "`n--- $vmName ---" -ForegroundColor Cyan
    $startTime = Get-Date
    $rowsForThisVm = @()
    $failureReason = $null

    try {
        $vmMatches = @(Invoke-WithTransientRetry -OperationName "Get-VM for $vmName" -ScriptBlock {
            @(Get-VM -Name $vmName -ErrorAction Stop)
        })
        if ($vmMatches.Count -eq 0) { throw "VM '$vmName' was not found in vCenter." }
        if ($vmMatches.Count -gt 1) { throw "VM name '$vmName' is ambiguous ($($vmMatches.Count) matches) - skipping for safety." }
        $vm = $vmMatches[0]

        if ($vm.PowerState -ne 'PoweredOn') { throw "VM is not powered on (state: $($vm.PowerState))." }

        $toolsRunning = $vm.ExtensionData.Guest.ToolsRunningStatus
        if ($toolsRunning -ne 'guestToolsRunning') { throw "VMware Tools is not running (status: $toolsRunning)." }

        if ($vm.ExtensionData.Guest.GuestFamily -ne 'windowsGuest') {
            throw "Guest OS is not Windows (family: $($vm.ExtensionData.Guest.GuestFamily))."
        }

        $detect = Get-VMSqlStatus -VM $vm -GuestCredential $guestCred
        if (-not $detect.Success) {
            Write-Host "  [diag] Raw guest output: '$($detect.RawOutput)'" -ForegroundColor DarkGray
            throw "Guest credential validation / detection failed: $($detect.ErrorMessage)"
        }
        $status = $detect.Status
        Write-Host "  [diag] Guest user: $($status.UserName)" -ForegroundColor DarkGray

        # Wrapped in @() before use - a single JSON match can deserialize as one bare object
        # instead of a 1-element array (the same PS/JSON collapse quirk documented elsewhere in
        # this repo).
        $dbEngineInstances = @($status.DbEngineInstances)

        # One row per VM, not per instance - multiple instances (if any) are merged into a single
        # readable SqlServer field (e.g. "Microsoft SQL Server 2022 - Enterprise Evaluation
        # Edition (16.0.1000.6)") instead of showing the raw, less meaningful instance name
        # (MSSQLSERVER/SQLEXPRESS/etc.) or producing extra rows. Distinct version/edition/build
        # combos are deduplicated before joining.
        if ($dbEngineInstances.Count -eq 0) {
            $rowsForThisVm += [PSCustomObject]@{ VMName = $vmName; SqlServer = '(none)'; Result = 'Not Installed'; Duration = '' }
        } else {
            $sqlServerJoined = ($dbEngineInstances |
                ForEach-Object { Get-SqlVersionDisplay -BuildNumber $_.BuildNumber -Edition $_.Edition } |
                Select-Object -Unique) -join ', '
            $rowsForThisVm += [PSCustomObject]@{ VMName = $vmName; SqlServer = $sqlServerJoined; Result = 'Installed'; Duration = '' }
        }

    } catch {
        $failureReason = $_.Exception.Message
    }

    $endTime = Get-Date
    $duration = ($endTime - $startTime).ToString('hh\:mm\:ss')

    if ($failureReason) {
        $failedChecks.Add([PSCustomObject]@{ VMName = $vmName; Reason = $failureReason })
        Write-Host "  FAILED TO CHECK: $failureReason" -ForegroundColor Red
    } else {
        foreach ($row in $rowsForThisVm) {
            $row.Duration = $duration
            $results.Add($row)
            $color = if ($row.Result -eq 'Installed') { 'Green' } else { 'DarkGray' }
            Write-Host "  [$($row.SqlServer)] $($row.Result)" -ForegroundColor $color
        }
    }
}

($results + $failedChecks) | Export-Csv -Path $ReportPath -NoTypeInformation -Encoding UTF8
Write-Host "`nReport written to: $ReportPath" -ForegroundColor Cyan

# Plain loop counters, not "(Where-Object {...}).Count" - a single matching object in Windows
# PowerShell 5.1 returns .Count = $null instead of 1 (same bug class documented in this repo for
# VMware_Weekly_HealthCheck.ps1 and hit live in Deploy-SplunkUniversalForwarder.ps1).
$totalVMs = $vmNames.Count
$installedCount = 0; $notInstalledCount = 0
$seenVMs = @{}
foreach ($r in $results) {
    if ($r.Result -eq 'Installed' -and -not $seenVMs.ContainsKey($r.VMName)) { $installedCount++; $seenVMs[$r.VMName] = $true }
    elseif ($r.Result -eq 'Not Installed') { $notInstalledCount++ }
}
$failedCount = $failedChecks.Count

$summary = [ordered]@{
    'Total VMs'        = $totalVMs
    'Installed'        = $installedCount
    'Not Installed'    = $notInstalledCount
    'Failed to Check'  = $failedCount
}

Write-Host "`n=== Summary ===" -ForegroundColor Cyan
foreach ($key in $summary.Keys) {
    Write-Host ("{0,-20}: {1}" -f $key, $summary[$key])
}

try {
    $dashboardHtml = Build-SqlDashboardHtml -Results $results -FailedChecks $failedChecks -Summary $summary -ScriptBuild $ScriptBuild
    [System.IO.File]::WriteAllText($ReportHtmlPath, $dashboardHtml, (New-Object System.Text.UTF8Encoding($false)))
    Write-Host "Dashboard written to: $ReportHtmlPath" -ForegroundColor Cyan
} catch {
    Write-Host "Could not write HTML dashboard: $($_.Exception.Message)" -ForegroundColor Yellow
}

#endregion ============================================================
