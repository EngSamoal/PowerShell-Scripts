# Read-only: shows last restart, old and new Windows build with install dates, and installed KBs. Changes nothing.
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
    # One single string with line breaks, so Intune receives it as one result
    Write-Output (@(
        "Last restart: $($boot.ToString($fmt, $ci))"
        "Restarted after OS update: $done"
        "----------------------------------------"
        "Old OS version: $oldVer"
        "Old OS installed on: $oldDate"
        "----------------------------------------"
        "Current OS version: $newTxt"
        "Current OS installed on: $inst"
        "----------------------------------------"
        "Installed OS updates (KBs): $kbTxt"
    ) -join "`r`n")
} catch {
    Write-Output ("Failed: " + $_.Exception.Message)
}
exit 0
