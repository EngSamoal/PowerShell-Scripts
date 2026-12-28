# Read-only: shows device name, Windows build and last restart time. Changes nothing.
try {
    $os = Get-CimInstance Win32_OperatingSystem -ErrorAction Stop
    $cv = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion' -ErrorAction Stop
    $boot = $os.LastBootUpTime.ToString('yyyy-MM-dd HH:mm', [Globalization.CultureInfo]::InvariantCulture)
    Write-Output ("{0} | Build {1}.{2} | Last restart {3}" -f $env:COMPUTERNAME, $cv.CurrentBuild, $cv.UBR, $boot)
    exit 0
} catch {
    Write-Output ("Check failed: " + $_.Exception.Message)
    exit 0
}
