# Read-only: shows last restart time and Windows build revision. Changes nothing.
# Kept short so the whole result fits in the Intune column. Time is the device's own clock.
try {
    $os = Get-CimInstance Win32_OperatingSystem -ErrorAction Stop
    $cv = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion' -ErrorAction Stop
    $boot = $os.LastBootUpTime.ToString('yyyy-MM-dd HH:mm', [Globalization.CultureInfo]::InvariantCulture)
    Write-Output ("{0} | {1}" -f $boot, $cv.UBR)
    exit 0
} catch {
    Write-Output ("Failed: " + $_.Exception.Message)
    exit 0
}
