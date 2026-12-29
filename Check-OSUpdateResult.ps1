# Read-only: shows last restart, old and new Windows build with install dates, installed KBs, and what started the restart. Changes nothing.
# Restart comes first, so it is visible in the Intune column. Times are the device's own clock.
$ProgressPreference = 'SilentlyContinue'
try {
    $ci   = [Globalization.CultureInfo]::InvariantCulture
    $fmt  = 'yyyy-MM-dd HH:mm'
    $boot = (Get-CimInstance Win32_OperatingSystem -ErrorAction Stop).LastBootUpTime
    $cv   = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion' -ErrorAction Stop
    $cbs  = 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing'

    # Every monthly update leaves a RollupFix package with its build and install time
    $pk = @(Get-ChildItem "$cbs\Packages" -ErrorAction Stop |
        Where-Object { $_.PSChildName -match '^Package_for_RollupFix~.*~~\d+\.(\d+)\.' } |
        ForEach-Object {
            $rev = [int]([regex]::Match($_.PSChildName, '~~\d+\.(\d+)\.').Groups[1].Value)
            $p = Get-ItemProperty $_.PSPath
            $t = ([int64]$p.InstallTimeHigh -shl 32) -bor ([int64]$p.InstallTimeLow -band 0xffffffffL)
            if ($t -gt 0) { [pscustomobject]@{ Rev = $rev; Time = [DateTime]::FromFileTime($t) } }
        } | Sort-Object Rev -Descending)
    $new = $pk | Where-Object { $_.Rev -eq $cv.UBR } | Select-Object -First 1
    $old = $pk | Where-Object { $_.Rev -lt $cv.UBR } | Select-Object -First 1

    $newTxt = "$($cv.CurrentBuild).$($cv.UBR)"
    $inst = 'Not found'; $done = 'Not confirmed'; $kbs = @()
    if ($new) {
        $inst = $new.Time.ToString($fmt, $ci)
        $pending = Test-Path "$cbs\RebootPending"
        # Windows finishes the install during the restart, so allow one hour between the two times
        if ($pending) { $done = 'Another restart is pending' }
        elseif ($boot -ge $new.Time.AddHours(-1)) { $done = 'Yes' }
        $kbs = @(Get-HotFix | Where-Object { $_.InstalledOn -and $_.InstalledOn.Date -ge $new.Time.Date.AddDays(-1) } |
            Sort-Object HotFixID -Unique | ForEach-Object { $_.HotFixID })
    }
    $kbTxt = 'Not found'; if ($kbs.Count) { $kbTxt = $kbs -join ', ' }
    $oldVer = 'Not found'; $oldDate = 'Not found'
    if ($old) { $oldVer = "$($cv.CurrentBuild).$($old.Rev)"; $oldDate = $old.Time.ToString($fmt, $ci) }
    # Windows records which program and account asked for each restart (System log, event 1074).
    # An update can restart twice, so show every request from the hour before the last start.
    $names = @{ 'MoUsoCoreWorker.exe' = 'Windows Update'; 'TrustedInstaller.exe' = 'Windows update installer' }
    $req = @(Get-WinEvent -FilterHashtable @{ LogName = 'System'; ProviderName = 'User32'; Id = 1074
            StartTime = $boot.AddHours(-1); EndTime = $boot.AddMinutes(1) } -ErrorAction SilentlyContinue |
        Sort-Object TimeCreated | ForEach-Object {
            $exe = Split-Path ($_.Properties[0].Value -replace '\s+\([^)]*\)$', '') -Leaf
            if ($names[$exe]) { $exe = "$($names[$exe]) [$exe]" }
            "$exe / $($_.Properties[6].Value) at $($_.TimeCreated.ToString($fmt, $ci))"
        })
    $by = 'No record found'; if ($req.Count) { $by = $req -join ', then ' }
    $now = Get-Date
    # The time now changes on every run, because Intune may not send a result that is the same as the last one
    # Must stay on ONE line: Intune keeps only the last line of the output
    Write-Output (@(
        "1) Last restart: $($boot.ToString($fmt, $ci))"
        "2) POS time now: $($now.ToString($fmt, $ci)) (UTC$($now.ToString('zzz', $ci)))"
        "3) Restarted after OS update: $done"
        "4) Old OS version: $oldVer (installed $oldDate)"
        "5) Current OS version: $newTxt (installed $inst)"
        "6) Installed OS updates (KBs): $kbTxt"
        "7) Restart started by: $by"
    ) -join '  |  ')
} catch {
    Write-Output ("Failed at $(Get-Date -Format s): " + ($_.Exception.Message -replace '\s+', ' '))
}
exit 0
