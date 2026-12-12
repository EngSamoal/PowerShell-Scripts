# SQL Server 2022 KB5133578, Splunk UF 10.6.2.5 and Azure Arc agent 1.71: check, install, verify
# Runs from the laptop through PowerCLI. Loading this file changes nothing on the servers.
# Uses: your current vCenter connection, C:\temp\vmlist.txt (one VM name per line), C:\temp\wincred.xml (Windows login).
# Load it first:  . C:\temp\Invoke-SqlSplunkArcRemediation.ps1   then run Test-Ha (read-only check of all servers).
$ListFile = 'C:\temp\vmlist.txt'
$CredFile = 'C:\temp\wincred.xml'
foreach ($x in $ListFile, $CredFile) { if (-not (Test-Path $x)) { throw "$x not found." } }
$AllVMs   = @(Get-Content $ListFile | ForEach-Object { $_.Trim() } | Where-Object { $_ } | Select-Object -Unique)
if (-not $AllVMs) { throw "$ListFile is empty." }
$Work     = 'C:\temp\Remediation'
$SqlBuild = '16.0.4335.5'
$SqlSha   = '8EAE3CEB86B6C0B949B9A51EF46BB797979A5FDD32EEA828E014462BE41E6EEB'
$ArcUrl   = 'https://gbl.his.arc.azure.com/azcmagent/1.71/AzureConnectedMachineAgent.msi'
$SplunkUrl= 'https://download.splunk.com/products/universalforwarder/releases/10.6.2.5/windows/splunkforwarder-10.6.2.5-b07ce3b48d58-windows-x64.msi'
$SqlFile  = "$Work\SQLServer2022-KB5133578-x64.exe"
$ArcFile  = "$Work\AzureConnectedMachineAgent-1.71.msi"
$SplFile  = "$Work\splunkforwarder-10.6.2.5-x64.msi"
New-Item -ItemType Directory $Work -Force | Out-Null

function Get-HaCredential { Import-Clixml $CredFile }
function Get-HaVM([string]$Name) {
  if ($AllVMs -notcontains $Name) { throw "$Name is not in $ListFile." }
  if (-not ($global:DefaultVIServers | Where-Object { $_.IsConnected })) { throw 'Not connected to vCenter. Connect first, then run this again.' }
  $vm = @(Get-VM -Name $Name -ErrorAction SilentlyContinue)
  if ($vm.Count -ne 1) { throw "$Name : found $($vm.Count) VMs in vCenter (expected 1). Stop here." }
  $vm[0]
}
function Invoke-Ha($vm, [string]$code) {
  (Invoke-VMScript -VM $vm -GuestCredential (Get-HaCredential) -ScriptType Powershell -ScriptText $code -ErrorAction Stop).ScriptOutput
}

$CheckCode = @'
$ProgressPreference='SilentlyContinue'
"Server      : $env:COMPUTERNAME"
"Date        : $(Get-Date -f 'yyyy-MM-dd HH:mm')"
"Last boot   : $((Get-CimInstance Win32_OperatingSystem).LastBootUpTime)"
"Admin rights: " + ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole('Administrators')
"Free C: GB  : " + [math]::Round((Get-PSDrive C).Free/1GB,1)
$p=(Test-Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending') -or (Test-Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\WindowsUpdate\Auto Update\RebootRequired')
"Reboot due  : $p"
$r='HKLM:\SOFTWARE\Microsoft\Microsoft SQL Server'
$n=Get-ItemProperty "$r\Instance Names\SQL" -ErrorAction SilentlyContinue
if($n){$n.PSObject.Properties|?{$_.Name -notlike 'PS*'}|%{
$s=Get-ItemProperty "$r\$($_.Value)\Setup"
$h=[int](Get-ItemProperty "$r\$($_.Value)\MSSQLServer\HADR" -ErrorAction SilentlyContinue).HADR_Enabled
"SQL instance: $($_.Name) | $($s.Edition) | Build $($s.PatchLevel) | Cluster=$(Test-Path "$r\$($_.Value)\Cluster") | AlwaysOn=$h"}}else{'SQL instance: none found'}
Get-Service|?{$_.Name -match '^(MSSQL|SQLAgent|SQLSERVERAGENT|ReportServer|SQLServerReportingServices|SplunkForwarder|himds)'}|%{"Service     : $($_.Name) = $($_.Status)"}
$a='C:\Program Files\AzureConnectedMachineAgent'
if(Test-Path "$a\azcmagent.exe"){"Arc version : $(& "$a\azcmagent.exe" version)"; & "$a\azcmagent.exe" show|?{$_ -match '^Agent Status'}}else{'Arc version : not installed'}
$u='C:\Program Files\SplunkUniversalForwarder'
if(Test-Path "$u\etc\splunk.version"){"Splunk      : $(Get-Content "$u\etc\splunk.version"|?{$_ -match '^VERSION'})"}else{'Splunk      : not installed'}
$f=@(Get-ChildItem $a,$u -Recurse -Include libcrypto*.dll,libssl*.dll -ErrorAction SilentlyContinue)
if($f){$f|%{"OpenSSL     : $($_.FullName) | $($_.VersionInfo.ProductVersion)"}}else{'OpenSSL     : no DLLs in the Arc or Splunk folders'}
'CHECK-DONE'
'@

function Test-Ha([string[]]$Name = $AllVMs) {
  foreach ($i in $Name) {
    try {
      $vm = Get-HaVM $i
      $out = Invoke-Ha $vm $CheckCode
      if ($out -notmatch 'CHECK-DONE') { throw "the check did not finish. Output: $out" }
      $file = "$Work\Evidence_$($vm.Name)_$(Get-Date -f yyyyMMdd_HHmmss).txt"
      $out | Set-Content $file
      "`n===== $($vm.Name) =====`n$out`nSaved: $file"
    } catch { "`n===== $i =====`nFAILED: $($_.Exception.Message)" }
  }
}

function Test-Signer($file, $who) {
  $s = Get-AuthenticodeSignature $file
  if ($s.Status -ne 'Valid' -or $s.SignerCertificate.Subject -notmatch $who) { throw "Signature check FAILED for $file" }
}
function Get-HaFiles {
  $ErrorActionPreference = 'Stop'; $ProgressPreference = 'SilentlyContinue'
  [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
  if (-not (Test-Path $SqlFile)) {
    $d = Get-ChildItem "$env:USERPROFILE\Downloads" -Filter '*KB5133578*.exe' | Sort-Object LastWriteTime -Descending | Select-Object -First 1
    if (-not $d) { throw 'SQL update not found in Downloads. Download KB5133578 first.' }
    Copy-Item $d.FullName $SqlFile
  }
  if ((Get-FileHash $SqlFile -Algorithm SHA256).Hash -ne $SqlSha) { Remove-Item $SqlFile; throw 'SQL update: SHA256 does not match the Microsoft page. Do not use this file.' }
  Test-Signer $SqlFile 'Microsoft'; 'SQL KB5133578   : OK (SHA256 + Microsoft signature)'
  Invoke-WebRequest $ArcUrl -OutFile $ArcFile -UseBasicParsing
  Test-Signer $ArcFile 'Microsoft'; 'Arc agent 1.71  : OK (Microsoft signature)'
  Invoke-WebRequest $SplunkUrl -OutFile $SplFile -UseBasicParsing
  Invoke-WebRequest "$SplunkUrl.sha512" -OutFile "$SplFile.sha512" -UseBasicParsing
  if ((Get-Content "$SplFile.sha512" -Raw) -notmatch (Get-FileHash $SplFile -Algorithm SHA512).Hash) { throw 'Splunk: SHA512 does not match.' }
  Test-Signer $SplFile 'Splunk'; 'Splunk 10.6.2.5 : OK (SHA512 + Splunk signature)'
}
function Copy-HaFiles([string]$Name) {
  $ErrorActionPreference = 'Stop'
  $vm = Get-HaVM $Name
  Invoke-Ha $vm 'New-Item -ItemType Directory C:\temp\Remediation -Force | Out-Null' | Out-Null
  foreach ($f in $SqlFile,$ArcFile,$SplFile) {
    $leaf = Split-Path $f -Leaf
    Copy-VMGuestFile -VM $vm -Source $f -Destination 'C:\temp\Remediation\' -LocalToGuest -GuestCredential (Get-HaCredential) -Force
    $h = "$(Invoke-Ha $vm "(Get-FileHash 'C:\temp\Remediation\$leaf' -Algorithm SHA256).Hash")".Trim()
    if ($h -ne (Get-FileHash $f -Algorithm SHA256).Hash) { throw "$leaf was not copied correctly" }
    "$($vm.Name): $leaf copied OK"
  }
}
function New-HaSnapshot([string]$Name) {
  $vm = Get-HaVM $Name
  New-Snapshot -VM $vm -Name "Pre-Remediation-$(Get-Date -f yyyyMMdd-HHmm)" -Description 'Before KB5133578, Splunk 10.6.2.5, Arc 1.71' -Memory:$false -Quiesce:$false -ErrorAction Stop |
    Select-Object VM, Name, Created | Format-List
}
function Assert-HaSnapshot($vm) {
  if (-not (Get-Snapshot -VM $vm | Where-Object { $_.Name -like 'Pre-Remediation-*' -or $_.Name -like 'Vulnerability Remediation*' })) { throw "$($vm.Name): take the snapshot first (New-HaSnapshot)" }
}

function Install-HaSql([string]$Name) {
  $vm = Get-HaVM $Name; Assert-HaSnapshot $vm
  $c = Invoke-Ha $vm $CheckCode
  if ($c -notmatch 'CHECK-DONE')             { throw "$($vm.Name): check did not finish. Nothing installed." }
  if ($c -notmatch 'Admin rights: True')     { throw "$($vm.Name): the login is not an administrator. Nothing installed." }
  if ($c -match 'Cluster=True|AlwaysOn=1')   { throw "$($vm.Name): cluster or Always On found. It needs a different order. Nothing installed." }
  if ($c -notmatch 'Build 16\.0\.')          { throw "$($vm.Name): no SQL Server 2022 instance found. Nothing installed." }
  if ($c -match 'Reboot due  : True')        { throw "$($vm.Name): a reboot is already pending. Run Restart-Ha first. Nothing installed." }
  if ([double]([regex]::Match($c,'Free C: GB  : ([\d.]+)').Groups[1].Value) -lt 10) { throw "$($vm.Name): less than 10 GB free on C:. Nothing installed." }
  "$($vm.Name): installing KB5133578. SQL Server stops now. Do not close this window."
  Invoke-Ha $vm @'
$x=Start-Process 'C:\temp\Remediation\SQLServer2022-KB5133578-x64.exe' -ArgumentList '/quiet','/IAcceptSQLServerLicenseTerms','/Action=Patch','/AllInstances' -Wait -PassThru
"Exit code: $($x.ExitCode)  (0 = success, 3010 = success and reboot needed, anything else = failed)"
Get-Content 'C:\Program Files\Microsoft SQL Server\160\Setup Bootstrap\Log\Summary.txt' -TotalCount 12 -ErrorAction SilentlyContinue
'@
}
function Restart-Ha([string]$Name) {
  $vm = Get-HaVM $Name
  $q = '(Get-CimInstance Win32_OperatingSystem).LastBootUpTime.ToString("yyyyMMddHHmmss")'
  $old = "$(Invoke-Ha $vm $q)".Trim()
  $null = Restart-VMGuest -VM $vm -Confirm:$true
  "$($vm.Name): waiting for Windows to come back (up to 20 minutes)"
  $end = (Get-Date).AddMinutes(20)
  while ((Get-Date) -lt $end) {
    Start-Sleep 30
    try { $new = "$(Invoke-Ha $vm $q)".Trim() } catch { continue }
    if ($new -match '^\d{14}$' -and $new -ne $old) { return "$($vm.Name): rebooted OK ($new)" }
  }
  "$($vm.Name): reboot NOT confirmed. Check the VM console in vCenter."
}
function Install-HaArc([string]$Name) {
  $vm = Get-HaVM $Name; Assert-HaSnapshot $vm
  Invoke-Ha $vm @'
if(-not(Test-Path 'C:\Program Files\AzureConnectedMachineAgent\azcmagent.exe')){'Arc is not installed here. Nothing done.';return}
$x=Start-Process msiexec.exe -ArgumentList '/i C:\temp\Remediation\AzureConnectedMachineAgent-1.71.msi /qn /norestart /l*v C:\temp\Remediation\arc.log' -Wait -PassThru
"Exit code: $($x.ExitCode)  (0 or 3010 = success)"
'@
}
function Install-HaSplunk([string]$Name) {
  $vm = Get-HaVM $Name; Assert-HaSnapshot $vm
  Invoke-Ha $vm @'
if(-not(Get-Service SplunkForwarder -ErrorAction SilentlyContinue)){'Splunk is not installed here. Nothing done.';return}
Stop-Service SplunkForwarder -Force
$x=Start-Process msiexec.exe -ArgumentList '/i C:\temp\Remediation\splunkforwarder-10.6.2.5-x64.msi AGREETOLICENSE=Yes /quiet /norestart /l*v C:\temp\Remediation\splunk.log' -Wait -PassThru
"Exit code: $($x.ExitCode)  (0 or 3010 = success)"
Start-Service SplunkForwarder -ErrorAction SilentlyContinue
"Splunk service: $((Get-Service SplunkForwarder).Status)"
'@
}
function Remove-HaSnapshot([string]$Name) {
  Get-Snapshot -VM (Get-HaVM $Name) | Where-Object { $_.Name -like 'Pre-Remediation-*' } | Remove-Snapshot -Confirm:$true
}
"Commands loaded. Nothing has been changed."
