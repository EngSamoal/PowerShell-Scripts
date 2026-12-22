# Windows Server 2025 security hardening (Qualys Policy Compliance): check, fix, undo
# Uses: your current vCenter connection, C:\temp\vmlist.txt (VM names), C:\temp\wincred.xml (Windows login).
#   . C:\temp\Invoke-CSHardening.ps1      loads the commands, changes nothing
#   Test-Cs                               read-only check of all servers; results in one CSV: C:\temp\CSHardening\CS_AllServers.csv
#   Set-Cs  <VM name>                     fixes one server (saves the old values first)
#   Undo-Cs <VM name>                     puts the old values back
# Never changed by Set-Cs (Status = DECISION): CID 2196, 2200 (can lock out local admin logon)
$ListFile = 'C:\temp\vmlist.txt'
$CredFile = 'C:\temp\wincred.xml'
$Work     = 'C:\temp\CSHardening'
foreach ($x in $ListFile, $CredFile) { if (-not (Test-Path $x)) { throw "$x not found." } }
$AllVMs = @(Get-Content $ListFile | ForEach-Object { $_.Trim() } | Where-Object { $_ } | Select-Object -Unique)
if (-not $AllVMs) { throw "$ListFile is empty." }
New-Item -ItemType Directory $Work -Force | Out-Null

$Worker = @'
param($Mode)
$ErrorActionPreference = 'Stop'
$root = 'HKLM:\SOFTWARE\Policies\Microsoft\Windows Defender'
$dir  = 'C:\temp\CSHardening'
$bak  = "$dir\before.json"
$asr  = 'Windows Defender Exploit Guard\ASR'
# CID ; category ; setting ; kind ; key or right ; value name ; type ; wanted ; reported
$list = @"
2181;1 User rights;Access this computer from the network;URA;SeNetworkLogonRight;;;S-1-5-32-544,S-1-5-11;Administrators, Backup Operators, Users, Everyone, Authenticated Users
2182;1 User rights;Act as part of the operating system;URA;SeTcbPrivilege;;;;Administrators
2186;1 User rights;Back up files and directories;URA;SeBackupPrivilege;;;S-1-5-32-544;Administrators, Backup Operators
2193;1 User rights;Create a token object;URA;SeCreateTokenPrivilege;;;;Administrators
2384;1 User rights;Force shutdown from a remote system;URA;SeRemoteShutdownPrivilege;;;S-1-5-32-544;Administrators, Backup Operators
2399;1 User rights;Restore files and directories;URA;SeRestorePrivilege;;;S-1-5-32-544;Administrators, Backup Operators
2196;1 User rights;Deny access to this computer from the network;DENY;SeDenyNetworkLogonRight;;;S-1-5-114;Guests
2200;1 User rights;Deny log on through Remote Desktop;DENY;SeDenyRemoteInteractiveLogonRight;;;S-1-5-113;Guests
13922;2 Defender ASR;ASR rules turned on;REG;$asr;ExploitGuard_ASR_Rules;DWord;1;Not set
13926;2 Defender ASR;Block obfuscated scripts;REG;$asr\Rules;5beb7efe-fd9a-4556-801d-275e5ffc04cc;String;1;Not set
13927;2 Defender ASR;Block JavaScript/VBScript from starting downloads;REG;$asr\Rules;d3e037e1-3eb8-44c8-a917-57927947596d;String;1;Not set
13929;2 Defender ASR;Block untrusted programs from USB;REG;$asr\Rules;b2b3f03d-6a65-4f7b-a9c7-1c7ef74a9ba4;String;1;Not set
13930;2 Defender ASR;Block password theft from LSASS;REG;$asr\Rules;9e6c4e1f-7d60-472f-ba1a-a39ef669e4b2;String;1;Not set
21377;2 Defender ASR;Block persistence through WMI;REG;$asr\Rules;e6db77e5-3df2-4cf1-b95a-636979351e5b;String;1;Not set
25357;2 Defender ASR;Block vulnerable signed drivers;REG;$asr\Rules;56a863a9-875e-4185-98a7-b882c64b5ce5;String;1;Not set
30455;2 Defender ASR;Rule c1db55ab (ransomware protection);REG;$asr\Rules;c1db55ab-c21a-4637-bb3f-a12568109d35;String;1;Not set
30456;2 Defender ASR;Rule a8f5898e (web shell creation);REG;$asr\Rules;a8f5898e-1dc8-49a9-9878-85004b8a61e6;String;1;Not set
4141;3 Defender cloud;Join Microsoft MAPS;REG;Spynet;SpynetReporting;DWord;2;Not set
10514;3 Defender cloud;Send safe file samples automatically;REG;Spynet;SubmitSamplesConsent;DWord;1;Not set
18284;3 Defender cloud;Cloud protection level High;REG;MpEngine;MpCloudBlockLevel;DWord;2;Not set
19166;3 Defender cloud;Block at First Sight;REG;Spynet;DisableBlockAtFirstSeen;DWord;0;Not set
14413;4 Defender scan;Block potentially unwanted apps;REG;;PUAProtection;DWord;1;Not set
9453;4 Defender scan;Scan removable drives;REG;Scan;DisableRemovableDriveScanning;DWord;0;Not set
29596;4 Defender scan;Scan excluded files in quick scans;REG;Scan;QuickScanIncludeExclusions;DWord;1;Not set
29594;4 Defender scan;Real-time protection during OOBE;REG;Real-Time Protection;OobeEnableRtpAndSigUpdate;DWord;1;Not set
29595;4 Defender scan;Report dropped Dynamic Signature events;REG;Reporting;EnableDynamicSignatureDroppedEventReporting;DWord;1;Not set
27615;4 Defender scan;Hide exclusions from local admins;REG;;HideExclusionsFromLocalAdmins;DWord;1;Not set
29592;4 Defender scan;Hide exclusions from local users;REG;;HideExclusionsFromLocalUsers;DWord;1;Not set
30458;5 Defender updates;Daily security updates channel (Broad);REG;;SignaturesRing;DWord;5;Not set
30459;5 Defender updates;Monthly engine updates channel (Broad);REG;;EngineRing;DWord;5;Not set
30460;5 Defender updates;Monthly platform updates channel (Broad);REG;;PlatformRing;DWord;5;Not set
4501;6 Audit;Audit Policy Change;AUD;{0CCE922F-69AE-11D9-BED3-505054503030};;;3;Success only (APP03 only)
30461;7 Network Protection;Allow Network Protection on Windows Server;REG;Windows Defender Exploit Guard\Network Protection;AllowNetworkProtectionOnWinServer;DWord;0;Not set
"@ -split "`r?`n" | Where-Object { $_ } | ForEach-Object {
  $p = $_ -split ';'
  [pscustomobject]@{ Cid=$p[0]; Cat=$p[1]; Name=$p[2]; Kind=$p[3]; Key=$p[4]; Val=$p[5]; Type=$p[6]; Want=$p[7]; Rep=$p[8] }
}
$names = @{ 'S-1-5-32-544'='Administrators'; 'S-1-5-32-551'='Backup Operators'; 'S-1-5-32-545'='Users'; 'S-1-1-0'='Everyone'; 'S-1-5-11'='Authenticated Users'; 'S-1-5-32-546'='Guests'; 'S-1-5-113'='Local account'; 'S-1-5-114'='Local account and member of Administrators' }
function Show-Sid($s) { $t = @($s -split ',' | Where-Object { $_ } | ForEach-Object { if ($names[$_]) { $names[$_] } else { $_ } }); if ($t) { $t -join ', ' } else { 'No one' } }
function Get-Rights {
  $f = "$dir\rights.inf"; secedit /export /cfg $f /areas USER_RIGHTS /quiet | Out-Null
  if (-not (Test-Path $f)) { throw 'secedit export failed (administrator rights needed)' }
  $h = @{}; Get-Content $f | ForEach-Object { if ($_ -match '^\s*(Se\w+)\s*=\s*(.*)$') { $h[$Matches[1]] = (($Matches[2] -split ',' | ForEach-Object { $_.Trim().TrimStart('*') } | Where-Object { $_ }) -join ',') } }
  Remove-Item $f; $h
}
function Set-Rights($map) {
  $f = "$dir\set.inf"; $log = "$dir\secedit.log"
  $l = @('[Unicode]','Unicode=yes','[Version]','signature="$CHICAGO$"','Revision=1','[Privilege Rights]')
  foreach ($k in $map.Keys) { $l += "$k = " + (($map[$k] -split ',' | Where-Object { $_ } | ForEach-Object { if ($_ -like 'S-1-*') { "*$_" } else { $_ } }) -join ',') }
  $l | Set-Content $f -Encoding Unicode
  # 1st choice: the system database, so a policy refresh (gpupdate) keeps the change
  $sys = "$env:windir\security\database\secedit.sdb"
  secedit /configure /db $sys /cfg $f /areas USER_RIGHTS /log $log /quiet | Out-Null; $rc = $LASTEXITCODE
  if ($rc -ne 0) {
    $why = if (Test-Path $log) { ((Get-Content $log | Where-Object { $_ -match 'error|fail|denied|cannot' } | Select-Object -Last 3) -join ' / ') } else { '' }
    "INFO|System security database refused the change (code $rc): $why"
    # 2nd choice: separate database (applies now, but a policy refresh may put the old rights back)
    secedit /configure /db "$dir\set.sdb" /cfg $f /areas USER_RIGHTS /quiet | Out-Null; $rc = $LASTEXITCODE
    if ($rc -eq 0) { 'INFO|User rights applied with a separate database. Check again after gpupdate /force.' }
  }
  Remove-Item $f,"$dir\set.*" -Force -ErrorAction SilentlyContinue
  if ($rc -ne 0) { throw "secedit configure failed, code $rc" }
}
function Get-RegPath($i) { if ($i.Key) { "$root\$($i.Key)" } else { $root } }
function Get-Reg($i) { $p = Get-RegPath $i; if (Test-Path -LiteralPath $p) { $o = Get-ItemProperty -LiteralPath $p; if ($o.PSObject.Properties[$i.Val]) { return "$($o.($i.Val))" } }; $null }
function Get-Aud($i) {
  $row = auditpol /get /subcategory:$($i.Key) /r | Where-Object { $_ } | ConvertFrom-Csv | Select-Object -First 1
  $t = @($row.PSObject.Properties)[4].Value; $n = 0; if ($t -match 'Success') { $n += 1 }; if ($t -match 'Failure') { $n += 2 }; "$n"
}
function Same-Set($a, $b) { ((@($a -split ',' | Where-Object { $_ }) | Sort-Object) -join ',') -eq ((@($b -split ',' | Where-Object { $_ }) | Sort-Object) -join ',') }
function Get-State {
  $r = Get-Rights
  foreach ($i in $list) {
    $c = $null; $ok = $false; $show = ''; $want = $i.Want
    switch ($i.Kind) {
      'URA'  { $c = "$($r[$i.Key])"; $extra = @($c -split ',' | Where-Object { $_ -and ($i.Want -split ',') -notcontains $_ }); $ok = $extra.Count -eq 0; $show = Show-Sid $c; $want = Show-Sid $i.Want }
      'DENY' { $c = "$($r[$i.Key])"; $ok = ($c -split ',') -contains $i.Want; $show = Show-Sid $c; $want = 'Includes: ' + (Show-Sid $i.Want) }
      'AUD'  { $c = Get-Aud $i; $ok = $c -eq '3'; $show = @('No auditing','Success','Failure','Success and Failure')[[int]$c]; $want = 'Success and Failure' }
      default { $c = Get-Reg $i; $ok = $c -eq $i.Want; $show = if ($null -eq $c) { 'Not set' } else { $c } }
    }
    $st = if ($ok) { 'OK' } elseif ($i.Kind -in 'DENY','HOLD') { 'DECISION' } else { 'TO FIX' }
    [pscustomobject]@{ I=$i; Cur=$c; Show=$show; Want=$want; St=$st }
  }
}
try {
  New-Item -ItemType Directory $dir -Force | Out-Null
  $cs = Get-CimInstance Win32_ComputerSystem
  'INFO|Joined to   : ' + $(if ($cs.PartOfDomain) { "DOMAIN $($cs.Domain)" } else { "WORKGROUP $($cs.Workgroup)" })
  'INFO|Login used  : ' + [Security.Principal.WindowsIdentity]::GetCurrent().Name
  try { $m = Get-MpComputerStatus; "INFO|Defender    : mode=$($m.AMRunningMode), real-time=$($m.RealTimeProtectionEnabled), tamper protection=$($m.IsTamperProtected)" } catch { 'INFO|Defender    : not available on this server' }
  if ($Mode -eq 'Set') {
    $s = @(Get-State)
    if (-not (Test-Path $bak)) { @($s | ForEach-Object { [pscustomobject]@{ Cid=$_.I.Cid; Cur=$_.Cur } }) | ConvertTo-Json | Set-Content $bak; "INFO|Old values saved: $bak" } else { "INFO|Old values already saved earlier: $bak (kept)" }
    $map = @{}
    foreach ($x in $s | Where-Object { $_.St -eq 'TO FIX' }) {
      $i = $x.I
      try {
        switch ($i.Kind) {
          'REG' { $p = Get-RegPath $i; if (-not (Test-Path -LiteralPath $p)) { New-Item -Path $p -Force | Out-Null }; $v = if ($i.Type -eq 'DWord') { [int]$i.Want } else { $i.Want }; New-ItemProperty -LiteralPath $p -Name $i.Val -Value $v -PropertyType $i.Type -Force | Out-Null }
          'AUD' { auditpol /set /subcategory:$($i.Key) /success:enable /failure:enable | Out-Null }
          'URA' {
            $odd = @($x.Cur -split ',' | Where-Object { $_ -and -not $names[$_] })
            if ($odd) { "INFO|SKIPPED CID $($i.Cid): other account has this right: $($odd -join ', ')" } else { $map[$i.Key] = $i.Want }
          }
        }
      } catch { "INFO|FAILED CID $($i.Cid): $($_.Exception.Message)" }
    }
    if ($map.Count) { try { Set-Rights $map } catch { "INFO|FAILED user rights: $($_.Exception.Message)" } }
  }
  if ($Mode -eq 'Undo') {
    if (-not (Test-Path $bak)) { throw "No saved values ($bak). Nothing to undo." }
    $old = @{}; foreach ($o in (Get-Content $bak -Raw | ConvertFrom-Json)) { $old["$($o.Cid)"] = $o.Cur }
    $map = @{}
    foreach ($i in $list | Where-Object { $_.Kind -in 'REG','URA','AUD' }) {
      $c = $old[$i.Cid]
      try {
        switch ($i.Kind) {
          'REG' { $p = Get-RegPath $i; if ($null -eq $c) { if ($null -ne (Get-Reg $i)) { Remove-ItemProperty -LiteralPath $p -Name $i.Val } } else { $v = if ($i.Type -eq 'DWord') { [int]$c } else { $c }; New-ItemProperty -LiteralPath $p -Name $i.Val -Value $v -PropertyType $i.Type -Force | Out-Null } }
          'AUD' { $n = [int]$c; $su = if ($n -band 1) { 'enable' } else { 'disable' }; $fa = if ($n -band 2) { 'enable' } else { 'disable' }; auditpol /set /subcategory:$($i.Key) /success:$su /failure:$fa | Out-Null }
          'URA' { $map[$i.Key] = "$c" }
        }
      } catch { "INFO|FAILED undo CID $($i.Cid): $($_.Exception.Message)" }
    }
    Set-Rights $map
    Rename-Item $bak "before_undone_$(Get-Date -f yyyyMMdd_HHmmss).json"; 'INFO|Old values restored.'
  }
  foreach ($x in Get-State) { 'ROW|' + (($x.I.Cid, $x.I.Cat, $x.I.Name, $x.I.Rep, $x.Show, $x.Want, $x.St) -join '|') }
  'CS-DONE'
} catch { "ERROR|$($_.Exception.Message)" }
'@

function Get-CsVM([string]$Name) {
  if ($AllVMs -notcontains $Name) { throw "$Name is not in $ListFile." }
  if (-not ($global:DefaultVIServers | Where-Object { $_.IsConnected })) { throw 'Not connected to vCenter. Connect first, then run this again.' }
  $vm = @(Get-VM -Name $Name -ErrorAction SilentlyContinue)
  if ($vm.Count -ne 1) { throw "$Name : found $($vm.Count) VMs in vCenter (expected 1)." }
  $vm[0]
}
function Invoke-Cs([string]$Name, [string]$Mode) {
  $vm = Get-CsVM $Name
  $cred = Import-Clixml $CredFile
  if ($Mode -eq 'Set' -and -not (Get-Snapshot -VM $vm)) { throw "$Name has no snapshot. Take one first. Nothing changed." }
  $f = "$Work\cs-worker.txt"; $Worker | Set-Content $f -Encoding UTF8
  Invoke-VMScript -VM $vm -GuestCredential $cred -ScriptType Powershell -ScriptText 'New-Item -ItemType Directory C:\temp\CSHardening -Force | Out-Null' -ErrorAction Stop | Out-Null
  Copy-VMGuestFile -VM $vm -Source $f -Destination 'C:\temp\CSHardening\' -LocalToGuest -GuestCredential $cred -Force -ErrorAction Stop
  $run = "& ([scriptblock]::Create((Get-Content 'C:\temp\CSHardening\cs-worker.txt' -Raw))) '$Mode'"
  $out = "$((Invoke-VMScript -VM $vm -GuestCredential $cred -ScriptType Powershell -ScriptText $run -ErrorAction Stop).ScriptOutput)" -split "`r?`n"
  if ($out -notcontains 'CS-DONE') { throw "did not finish. Output: $($out -join ' ')" }
  $when = Get-Date -f 'yyyy-MM-dd HH:mm'
  Write-Host "`n===== $Name ($Mode) =====" -ForegroundColor Cyan
  $out | Where-Object { $_ -like 'INFO|*' } | ForEach-Object { Write-Host $_.Substring(5) }
  $rows = @($out | Where-Object { $_ -like 'ROW|*' } | ForEach-Object { $p = $_ -split '\|'; [pscustomobject]@{ Server=$Name; CID=$p[1]; Category=$p[2]; Setting=$p[3]; Reported=$p[4]; Current=$p[5]; Expected=$p[6]; Status=$p[7]; Checked=$when } })
  $sh = { param($s) foreach ($p in @(@('Deny access to this computer from the network','Deny network logon'), @('Deny log on through Remote Desktop','Deny RDP logon'), @('Access this computer from the network','Network logon'), @('Act as part of the operating system','Act as part of OS'), @('Force shutdown from a remote system','Force remote shutdown'), @('Block JavaScript/VBScript from starting downloads','Block JS/VBS downloads'), @('Report dropped Dynamic Signature events','Report dropped Dyn. Signatures'), @('Allow Network Protection on Windows Server','Network Protection on Server'), @(' channel (Broad)',' (Broad)'), @('Local account and member of Administrators','Local admin accounts'), @('Includes: ','incl. '), @('Authenticated Users','Auth Users'), @('Administrators','Admins'), @('Backup Operators','Backup Ops'), @('Success and Failure','Success+Failure'))) { $s = $s.Replace($p[0], $p[1]) }; $s }
  $disp = @($rows | ForEach-Object { [pscustomobject]@{ CID=$_.CID; Status=$_.Status; Setting=(& $sh "$($_.Setting)"); Current=(& $sh "$($_.Current)"); Expected=(& $sh "$($_.Expected)") } })
  $w = @{}; foreach ($k in 'Setting','Current') { $w[$k] = 2 + [Math]::Max($k.Length, [int](@($disp | ForEach-Object { "$($_.$k)".Length }) | Measure-Object -Maximum).Maximum) }
  $fmt = '{0,-6} {1,-9} {2,-' + $w['Setting'] + '} {3,-' + $w['Current'] + '} {4}'
  Write-Host ($fmt -f 'CID','STATUS','SETTING','CURRENT','EXPECTED')
  foreach ($r in $disp) {
    $c = switch ($r.Status) { 'OK' { 'Green' } 'TO FIX' { 'Red' } default { 'Yellow' } }
    Write-Host ($fmt -f $r.CID, $r.Status, $r.Setting, $r.Current, $r.Expected) -ForegroundColor $c
  }
  $nOk = @($rows | Where-Object Status -eq 'OK').Count; $nFix = @($rows | Where-Object Status -eq 'TO FIX').Count; $nDec = @($rows | Where-Object Status -eq 'DECISION').Count; $bg = if ($nFix) { 'DarkRed' } else { 'DarkGreen' }
  Write-Host ''; Write-Host (' OK: {0}   TO FIX: {1}   DECISION: {2} ' -f $nOk, $nFix, $nDec) -ForegroundColor White -BackgroundColor $bg; Write-Host ''
  # one CSV for all servers: this server's rows are replaced, other servers are kept
  $old = @(); if (Test-Path $AllCsv) { try { $old = @(Import-Csv $AllCsv -ErrorAction Stop | Where-Object Server -ne $Name) } catch { } }
  $all = @($old) + $rows | Sort-Object Server, { [int]$_.CID }
  try { $all | Export-Csv $AllCsv -NoTypeInformation -ErrorAction Stop; Write-Host "Saved: $AllCsv" }
  catch {
    $alt = "$Work\CS_AllServers_$(Get-Date -f yyyyMMdd_HHmmss).csv"; $all | Export-Csv $alt -NoTypeInformation
    Write-Host "CS_AllServers.csv is open in Excel, so it could not be updated. Close Excel and run again. This run saved to: $alt" -ForegroundColor Yellow
  }
}
$AllCsv = "$Work\CS_AllServers.csv"
function Cut([string]$s, [int]$n) { if ($s.Length -le $n) { $s } else { $s.Substring(0, $n - 2) + '..' } }
function Test-Cs([string[]]$Name = $AllVMs) {
  foreach ($n in $Name) { try { Invoke-Cs $n 'Check' } catch { Write-Host "`n===== $n =====`nFAILED: $($_.Exception.Message)" -ForegroundColor Red } }
  if (Test-Path $AllCsv) {
    Write-Host "`n===== ALL SERVERS =====" -ForegroundColor Cyan
    Import-Csv $AllCsv | Group-Object Server | ForEach-Object { Write-Host ('{0,-16} OK: {1,-4} TO FIX: {2,-4} DECISION: {3,-4} checked {4}' -f $_.Name, @($_.Group | Where-Object Status -eq 'OK').Count, @($_.Group | Where-Object Status -eq 'TO FIX').Count, @($_.Group | Where-Object Status -eq 'DECISION').Count, $_.Group[0].Checked) }
  }
}
function Set-Cs([Parameter(Mandatory)][string]$Name)  { Invoke-Cs $Name 'Set' }
function Undo-Cs([Parameter(Mandatory)][string]$Name) { Invoke-Cs $Name 'Undo' }
"Hardening commands loaded. Nothing has been changed."
