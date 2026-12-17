<#
.SYNOPSIS
    Takes a pre-patching snapshot of every VM listed in a text file, and reports
    honestly which ones were really created.

.DESCRIPTION
    Replaces the inline loop that printed "created successfully" even when
    New-Snapshot had just failed with
        "Operation is not valid due to the current state of the object."

    What is different:
      * Every VM is wrapped in try/catch, so an error is caught per VM and the
        "success" line is never printed after a failure.
      * New-Snapshot runs with -RunAsync and the task is polled with Get-Task.
        The "Operation is not valid due to the current state of the object"
        error (and Client20_QueryServiceImpl_WaitForUpdates_ViError) is thrown by
        PowerCLI's own client-side wait for the task, very often inside
        PowerShell ISE. The snapshot task on vCenter frequently still finishes.
        Polling avoids that wait.
      * The result is VERIFIED with Get-Snapshot: a VM is only reported OK when
        the snapshot can actually be found on it.
      * The snapshot name has no ':' in it (HHmm instead of HH:mm).
      * A summary table is printed at the end and saved as a CSV next to the VM
        list, so failed VMs can be retried.

.PARAMETER VMListPath
    Text file with one VM name per line. Blank lines and lines starting with #
    are ignored. Default: C:\Temp\vmlist.txt

.PARAMETER SnapshotPrefix
    e.g. Monthly-Patching-Dec2026-CHG0002866. Asked for if not given.

.PARAMETER Description
    Snapshot description. Asked for if not given.

.PARAMETER NoMemory
    Take the snapshot without VM memory (faster, smaller; default includes memory
    for powered-on VMs, as before).

.PARAMETER TimeoutMinutes
    How long to wait for each snapshot task. Default 30.

.EXAMPLE
    Connect-VIServer vcenter.example.local
    .\New-PatchingSnapshots.ps1 -SnapshotPrefix Monthly-Patching-Dec2026-CHG0002866 -Description "Monthly patching CHG0002866"
#>
[CmdletBinding()]
param(
    [string]$VMListPath = 'C:\Temp\vmlist.txt',
    [string]$SnapshotPrefix,
    [string]$Description,
    [switch]$NoMemory,
    [int]$TimeoutMinutes = 30
)

$ScriptBuild = 'New-PatchingSnapshots build 2026-12-17.1'
Write-Host $ScriptBuild -ForegroundColor Cyan

# ---------- Pre-checks ----------
if (-not (Get-Command New-Snapshot -ErrorAction SilentlyContinue)) {
    Write-Host 'PowerCLI is not loaded. Run: Import-Module VMware.PowerCLI' -ForegroundColor Red
    return
}
$connected = @($global:DefaultVIServers | Where-Object { $_.IsConnected })
if ($connected.Count -eq 0) {
    Write-Host 'Not connected to vCenter. Run Connect-VIServer <vcenter> first.' -ForegroundColor Red
    return
}
Write-Host ("Connected to: {0}" -f (($connected | ForEach-Object { $_.Name }) -join ', '))

if (-not (Test-Path -LiteralPath $VMListPath)) {
    Write-Host "VM list not found: $VMListPath" -ForegroundColor Red
    return
}
$VMList = @(Get-Content -LiteralPath $VMListPath |
    ForEach-Object { $_.Trim() } |
    Where-Object { $_ -and -not $_.StartsWith('#') } |
    Select-Object -Unique)
if ($VMList.Count -eq 0) {
    Write-Host "No VM names found in $VMListPath" -ForegroundColor Red
    return
}

if (-not $SnapshotPrefix) { $SnapshotPrefix = Read-Host 'Enter snapshot name' }
if (-not $Description)    { $Description    = Read-Host 'Enter snapshot description' }
$SnapshotPrefix = $SnapshotPrefix.Trim()
if (-not $SnapshotPrefix) { Write-Host 'Snapshot name cannot be empty.' -ForegroundColor Red; return }

# No ':' in the name - HHmm, not HH:mm
$SnapshotName = '{0}-{1}' -f $SnapshotPrefix, (Get-Date -Format 'dd MMM yyyy HHmm')
$IncludeMemory = -not $NoMemory

Write-Host ''
Write-Host "Snapshot name : $SnapshotName"
Write-Host "Description   : $Description"
Write-Host "Memory        : $IncludeMemory"
Write-Host "VMs           : $($VMList.Count)"
Write-Host ''

# ---------- Helpers ----------
function Get-TaskErrorText {
    param($Task)
    try {
        $info = $Task.ExtensionData.Info
        if ($info -and $info.Error -and $info.Error.LocalizedMessage) { return $info.Error.LocalizedMessage }
    } catch { }
    if ($Task.Result) { return [string]$Task.Result }
    return 'Task reported Error (no message returned by vCenter)'
}

function Find-Snapshot {
    param($VM, [string]$Name)
    try {
        return @(Get-Snapshot -VM $VM -Name $Name -ErrorAction Stop)
    } catch {
        return @()
    }
}

# ---------- Main loop ----------
$results = New-Object System.Collections.Generic.List[object]
$i = 0

foreach ($VMName in $VMList) {
    $i++
    Write-Host ("[{0}/{1}] Creating snapshot for {2}" -f $i, $VMList.Count, $VMName)

    $row = [ordered]@{
        VM           = $VMName
        PowerState   = ''
        Status       = ''
        SnapshotName = $SnapshotName
        Created      = ''
        SizeGB       = ''
        Notes        = ''
    }

    try {
        $VM = @(Get-VM -Name $VMName -ErrorAction Stop)
        if ($VM.Count -gt 1) { throw "More than one VM is named '$VMName' - snapshot it by hand." }
        $VM = $VM[0]
        $row.PowerState = [string]$VM.PowerState

        $existing = Find-Snapshot -VM $VM -Name $SnapshotName
        if ($existing.Count -gt 0) {
            $row.Status  = 'Already exists'
            $row.Created = $existing[0].Created.ToString('yyyy-MM-dd HH:mm:ss')
            $row.SizeGB  = [math]::Round($existing[0].SizeGB, 2)
            $row.Notes   = 'A snapshot with this name was already there; not taken again.'
            Write-Host "  Snapshot already exists on $VMName - skipped." -ForegroundColor Yellow
            $results.Add([pscustomobject]$row)
            continue
        }

        # Memory only applies to a powered-on VM
        $useMemory = $IncludeMemory -and ($VM.PowerState -eq 'PoweredOn')

        $taskError = $null
        try {
            $task = New-Snapshot -VM $VM -Name $SnapshotName -Description $Description `
                                 -Memory:$useMemory -Quiesce:$false -RunAsync -ErrorAction Stop

            $deadline = (Get-Date).AddMinutes($TimeoutMinutes)
            do {
                Start-Sleep -Seconds 5
                $task = Get-Task -Id $task.Id -ErrorAction Stop
            } while ($task.State -in @('Running', 'Queued') -and (Get-Date) -lt $deadline)

            if ($task.State -eq 'Error') {
                $taskError = Get-TaskErrorText -Task $task
            } elseif ($task.State -ne 'Success') {
                $taskError = "Task still '$($task.State)' after $TimeoutMinutes min - check Recent Tasks in vCenter."
            }
        } catch {
            # Client-side failure (e.g. "Operation is not valid due to the current state
            # of the object"). The task may still have worked on vCenter - verify below.
            $taskError = $_.Exception.Message
        }

        # Give vCenter a moment, then trust only what Get-Snapshot actually finds
        $found = @()
        foreach ($wait in 0, 5, 10, 15) {
            if ($wait) { Start-Sleep -Seconds $wait }
            $found = Find-Snapshot -VM $VM -Name $SnapshotName
            if ($found.Count -gt 0) { break }
        }

        if ($found.Count -gt 0) {
            $row.Created = $found[0].Created.ToString('yyyy-MM-dd HH:mm:ss')
            $row.SizeGB  = [math]::Round($found[0].SizeGB, 2)
            if ($taskError) {
                $row.Status = 'OK (verified)'
                $row.Notes  = "PowerCLI reported '$taskError' but the snapshot exists on the VM."
                Write-Host "  Snapshot verified on $VMName (PowerCLI warning ignored: $taskError)" -ForegroundColor Green
            } else {
                $row.Status = 'OK'
                Write-Host "  Snapshot '$SnapshotName' created and verified for $VMName" -ForegroundColor Green
            }
        } else {
            $row.Status = 'FAILED'
            $row.Notes  = if ($taskError) { $taskError } else { 'Task finished but the snapshot was not found on the VM.' }
            Write-Host "  FAILED for ${VMName}: $($row.Notes)" -ForegroundColor Red
        }
    } catch {
        $row.Status = 'FAILED'
        $row.Notes  = $_.Exception.Message
        Write-Host "  FAILED for ${VMName}: $($row.Notes)" -ForegroundColor Red
    }

    $results.Add([pscustomobject]$row)
    Start-Sleep -Seconds 2
}

# ---------- Summary ----------
Write-Host ''
Write-Host '================ SUMMARY ================' -ForegroundColor Cyan
$results | Format-Table VM, PowerState, Status, Created, SizeGB, Notes -AutoSize -Wrap | Out-String -Width 250 | Write-Host

$ok     = @($results | Where-Object { $_.Status -like 'OK*' -or $_.Status -eq 'Already exists' }).Count
$failed = @($results | Where-Object { $_.Status -eq 'FAILED' })
Write-Host ("Snapshots present: {0} of {1}" -f $ok, $results.Count) -ForegroundColor $(if ($failed.Count) { 'Yellow' } else { 'Green' })
if ($failed.Count) {
    Write-Host ("FAILED ({0}): {1}" -f $failed.Count, (($failed | ForEach-Object { $_.VM }) -join ', ')) -ForegroundColor Red
}

$logDir = Split-Path -Parent $VMListPath
if (-not $logDir) { $logDir = '.' }
$csvPath = Join-Path $logDir ("SnapshotResults_{0}.csv" -f (Get-Date -Format 'yyyyMMdd_HHmmss'))
try {
    $results | Export-Csv -LiteralPath $csvPath -NoTypeInformation -Encoding UTF8
    Write-Host "Results saved to: $csvPath"
} catch {
    Write-Host "Could not save results CSV to ${csvPath}: $($_.Exception.Message)" -ForegroundColor Yellow
}
