# Get-WindowsActivationReport.ps1
# Lists every Windows VM on the ALREADY CONNECTED vCenters: #, Site, VM Name, IP, Full OS, Activation Status.
# Read-only. Output: one-tab Excel file in C:\Temp. Templates and Linux VMs are not listed.
# Needs: PowerCLI (connected), ImportExcel module, and a Windows admin login for the VMs.
# Run:   .\Get-WindowsActivationReport.ps1

$ScriptBuild = 'WinActivation 2026-12-29.4'
Write-Host "Build: $ScriptBuild" -ForegroundColor Cyan
$ErrorActionPreference = 'Stop'

#region ---------- SETTINGS (edit here) ----------
$Sites = @{                                   # vCenter IP = Site name
    '10.50.10.10' = 'SixFlags'                # VMs named AQ* on this vCenter are reported as AquaArabia
    '10.52.6.140' = 'SEVEN Tabuk'
    '10.61.6.140' = 'SEVEN ABHA'
    '10.11.7.120' = 'SEVEN Alhamra'
    '10.8.20.10'  = 'GOLF'
    '10.7.53.6'   = 'AMC'
}
$CredFiles = 'C:\temp\wincred*.xml'           # all matching files are used (wincred1.xml, wincred2.xml ...); none = you are asked
$OutFile   = "C:\Temp\Windows_Activation_$(Get-Date -Format 'yyyyMMdd_HHmmss').xlsx"
$Colors = @{                                  # background, text
    'Header'          = '#0F766E', '#FFFFFF'  # teal
    'Stripe'          = '#E6F4F1', '#000000'  # light teal, every second row
    'Activated'       = '#1E8449', '#FFFFFF'  # green
    'Not Activated'   = '#C0392B', '#FFFFFF'  # red
    'Unable to Check' = '#F5B041', '#3D2B00'  # amber
}
#endregion

# Runs inside each VM: real OS name + Windows license status (the same source slmgr uses)
$GuestScript = @'
$ErrorActionPreference = 'Stop'
try {
    $os = (Get-WmiObject Win32_OperatingSystem).Caption -replace '[\u00AE\u2122]', ''
    $lic = @(Get-WmiObject SoftwareLicensingProduct -Filter 'PartialProductKey IS NOT NULL' |
        Where-Object { $_.ApplicationID -eq '55c92734-d682-4d71-983e-d6ec3f16059f' -and -not $_.LicenseIsAddon } |
        ForEach-Object { [int]$_.LicenseStatus })
    $code = if ($lic -contains 1) { 1 } elseif ($lic.Count) { $lic[0] } else { 'NoKey' }
    'RESULT|' + $os.Trim() + '|' + $code + '|'
} catch { 'FAILED|' + $_.Exception.Message + '|' }
'@
$StatusText = @{
    '1' = 'Activated'
    '0' = 'Not Activated - Unlicensed'
    '2' = 'Not Activated - Grace period'
    '3' = 'Not Activated - Grace period (expired or hardware changed)'
    '4' = 'Not Activated - Non-genuine grace period'
    '5' = 'Not Activated - Notification mode'
    '6' = 'Not Activated - Extended grace period'
    'NoKey' = 'Not Activated - No product key'
}

#region ---------- Checks ----------
if (-not (Get-Module -ListAvailable ImportExcel)) { throw 'ImportExcel is missing. Run: Install-Module ImportExcel -Scope CurrentUser' }
$servers = @($global:DefaultVIServers | Where-Object { $_.IsConnected })
if (-not $servers) { throw 'No connected vCenter. Run Connect-VIServer first.' }
$creds = @(foreach ($f in Get-ChildItem $CredFiles -ErrorAction SilentlyContinue | Sort-Object Name) {
    try { $c = [pscredential](Import-Clixml $f.FullName); $c; Write-Host "Login file: $($f.Name) ($($c.UserName))" }
    catch { Write-Warning "$($f.Name) skipped - it must be created on this PC by the same Windows user who runs this script" }
})
if (-not $creds) { $creds = @(Get-Credential -Message 'Windows admin login for the VMs') }
if (-not $creds) { throw 'No Windows login was given.' }
New-Item -ItemType Directory -Path (Split-Path $OutFile) -Force | Out-Null
#endregion

#region ---------- Find all Windows VMs ----------
$seen = @{}
$list = @(foreach ($srv in $servers) {
    $id = "$($srv.ExtensionData.Content.About.InstanceUuid)"
    if ($id -and $seen[$id]) { continue }     # same vCenter connected twice (IP and name)
    $seen[$id] = $true

    # Site from the vCenter IP (also works when connected by name); unknown vCenter = its own name
    $ips  = @($srv.Name) + @(try { [Net.Dns]::GetHostAddresses($srv.Name) | ForEach-Object { "$_" } } catch { })
    $site = $ips | Where-Object { $Sites[$_] } | ForEach-Object { $Sites[$_] } | Select-Object -First 1
    if (-not $site) { $site = $srv.Name; Write-Warning "$($srv.Name) is not in `$Sites - its name is used as the site" }

    foreach ($vm in Get-VM -Server $srv) {
        $v = $vm.ExtensionData
        # What VMware Tools reports wins; the VM's configured OS is used only if Tools reports nothing
        $winVM = if ($v.Guest.GuestFamily) { $v.Guest.GuestFamily -eq 'windowsGuest' } else { $v.Config.GuestId -like 'win*' }
        if ($winVM) {
            [pscustomobject]@{ VM = $vm; Server = $srv; Site = $(if ($site -eq 'SixFlags' -and $vm.Name -like 'AQ*') { 'AquaArabia' } else { $site }) }
        }
    }
})
if (-not $list) { throw 'No Windows VMs found on the connected vCenters.' }
Write-Host "Windows VMs found: $($list.Count)" -ForegroundColor Cyan
#endregion

#region ---------- Check each VM ----------
$n = 0
$lastGood = @{}                                # site -> login that worked last; it is tried first to limit failed logins
$rows = foreach ($item in $list) {
    $n++; $vm = $item.VM; $v = $vm.ExtensionData
    Write-Host "[$n/$($list.Count)] $($item.Site) - $($vm.Name) ... " -NoNewline

    $ip = @(@($v.Guest.IpAddress) + @($v.Guest.Net | ForEach-Object { $_.IpAddress }) |
        Where-Object { $_ -match '^\d+(\.\d+){3}$' -and $_ -notlike '169.254.*' } | Select-Object -Unique) -join ', '
    $os = if ($v.Guest.GuestFullName) { $v.Guest.GuestFullName } else { $v.Config.GuestFullName }
    $os = "$os (per vCenter)"                 # replaced below by the exact name read from Windows

    if ("$($vm.PowerState)" -ne 'PoweredOn') { $status = 'Unable to Check - VM is not powered on' }
    elseif (-not $v.Guest.GuestOperationsReady) { $status = 'Unable to Check - VMware Tools not ready' }
    else {
        $good = $lastGood[$item.Site]
        foreach ($cred in @($creds | Where-Object { $_ -eq $good }) + @($creds | Where-Object { $_ -ne $good })) {
            try {
                $out = "$((Invoke-VMScript -VM $vm -Server $item.Server -GuestCredential $cred -ScriptText $GuestScript -ScriptType Powershell).ScriptOutput)"
                $lastGood[$item.Site] = $cred
                if ($out -match 'RESULT\|(.*?)\|(\w+)\|') {
                    $os = $Matches[1]; $code = $Matches[2]
                    $status = if ($StatusText[$code]) { $StatusText[$code] } else { "Unable to Check - Unknown license code $code" }
                }
                elseif ($out -match 'FAILED\|([^|]*)\|') { $status = "Unable to Check - $($Matches[1])" }
                else { $status = 'Unable to Check - No answer from Windows' }
                break
            } catch {
                $status = "Unable to Check - $($_.Exception.Message)" -replace '\s+', ' '
                if ($status -notmatch 'logon|login|password|authenticat|credential') { break }   # next login only if this one was rejected
                $status = "Unable to Check - Windows login rejected (tried $($creds.Count))"
            }
        }
    }
    Write-Host $status -ForegroundColor $(if ($status -eq 'Activated') { 'Green' } elseif ($status -like 'Not*') { 'Red' } else { 'Yellow' })

    [pscustomobject]@{
        'Site' = $item.Site; 'VM Name' = $vm.Name; 'IP' = $(if ($ip) { $ip } else { 'N/A' }); 'Full OS' = $os; 'Activation Status' = $status
    }
}
#endregion

#region ---------- Excel ----------
Import-Module ImportExcel
$i = 0
$xl = $rows | Sort-Object Site, 'VM Name' | ForEach-Object { $i++; $_ | Select-Object @{ n = '#'; e = { $i } }, * } | Export-Excel -Path $OutFile -WorksheetName 'Windows Activation' -TableName 'WindowsActivation' `
    -TableStyle None -FreezeTopRow -NoNumberConversion '*' -PassThru
$ws = $xl.Workbook.Worksheets['Windows Activation']
$last = $ws.Dimension.End.Row
function Color($Hex) { [System.Drawing.ColorTranslator]::FromHtml($Hex) }

Set-ExcelRange -Worksheet $ws -Range "A1:F$last" -FontName 'Calibri' -FontSize 11 -VerticalAlignment Center -BorderTop Thin -BorderBottom Thin -BorderLeft Thin -BorderRight Thin -BorderColor (Color '#BFBFBF')
Set-ExcelRange -Worksheet $ws -Range 'A1:F1' -Bold -FontSize 12 -FontColor (Color $Colors['Header'][1]) -BackgroundColor (Color $Colors['Header'][0]) -HorizontalAlignment Center
$ws.Row(1).Height = 26
$widths = 7, 18, 32, 30, 58, 62
1..6 | ForEach-Object { $ws.Column($_).Width = $widths[$_ - 1] }
$ws.Cells["D2:F$last"].Style.WrapText = $true
$ws.Cells["A2:A$last"].Style.HorizontalAlignment = 'Center'

# Status colours, then stripes (SUBTOTAL counts visible rows only, so stripes stay even when filtered)
foreach ($t in 'Activated', 'Not Activated', 'Unable to Check') {
    Add-ConditionalFormatting -Worksheet $ws -Address "F2:F$last" -RuleType BeginsWith -ConditionValue $t -BackgroundColor (Color $Colors[$t][0]) -ForegroundColor (Color $Colors[$t][1]) -Bold
}
Add-ConditionalFormatting -Worksheet $ws -Address "A2:E$last" -RuleType Expression -ConditionValue '=MOD(SUBTOTAL(103,$B$2:$B2),2)=0' -BackgroundColor (Color $Colors['Stripe'][0]) -ForegroundColor (Color $Colors['Stripe'][1])
$ws.PrinterSettings.Orientation = 'Landscape'
$ws.PrinterSettings.FitToPage = $true
$ws.PrinterSettings.FitToHeight = 0
Close-ExcelPackage $xl
#endregion

$rows | Group-Object { ($_.'Activation Status' -split ' - ')[0] } | ForEach-Object { Write-Host "$($_.Name): $($_.Count)" }
Write-Host "Report saved: $OutFile" -ForegroundColor Green
