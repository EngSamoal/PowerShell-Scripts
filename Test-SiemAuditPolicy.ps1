# SIEM critical Windows event codes (Critical_Windows_Event_Codes.xlsx): READ-ONLY check
# Changes nothing on any server. Uses: your current vCenter connection, C:\temp\vmlist.txt (VM names),
# C:\temp\wincred.xml (Windows login, must be a local administrator).
#   . C:\temp\Test-SiemAuditPolicy.ps1    loads the commands, changes nothing
#   Test-Siem <VM name>                   check one server (pilot)
#   Test-Siem                             check every server in vmlist.txt, saves one combined CSV
#   Test-SiemLocal                        check the machine you are on (run PowerShell as Administrator)
# Status: OK | MISSING (setting not as required) | REVIEW (look at the value yourself) | SEEN / NONE (event
# found in local log or not; NONE alone is not a failure) | N/A (role not on this server) | INFO | ERROR
$ListFile = 'C:\temp\vmlist.txt'
$CredFile = 'C:\temp\wincred.xml'
$Work     = 'C:\temp\SiemAudit'
New-Item -ItemType Directory $Work -Force | Out-Null

$Worker = @'
$ErrorActionPreference = 'Stop'
function Out-Row($cat, $ids, $check, $cur, $exp, $st) { 'ROW|' + ((@($cat, $ids, $check, $cur, $exp, $st) | ForEach-Object { ("$_" -replace '[\|\r\n\t]+', ' ').Trim() }) -join '|') }
function Get-RegVal($path, $name) { try { (Get-ItemProperty -LiteralPath $path -Name $name -ErrorAction Stop).$name } catch { $null } }
function Get-Last($log, $id) {
  try { Get-WinEvent -FilterHashtable @{ LogName = $log; Id = $id } -MaxEvents 1 -ErrorAction Stop }
  catch { if ($_.FullyQualifiedErrorId -like 'NoMatchingEventsFound*') { $null } else { throw } }
}
function Get-Data($evt, $name) { (([xml]$evt.ToXml()).Event.EventData.Data | Where-Object { $_.Name -eq $name }).'#text' }
function Out-Seen($cat, $log, $id) {
  try {
    $e = Get-Last $log $id
    if ($e) { Out-Row $cat $id "Last event $id in local '$log' log" $e.TimeCreated.ToString('yyyy-MM-dd HH:mm') 'evidence only' 'SEEN' }
    else    { Out-Row $cat $id "Last event $id in local '$log' log" 'none in log' 'evidence only (none is not a failure)' 'NONE' }
  } catch { Out-Row $cat $id "Last event $id in local '$log' log" $_.Exception.Message '' 'ERROR' }
}
try {
  if (-not ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
    throw "Not running as an elevated administrator ($env:USERNAME). Results would be wrong (Security log looks empty). Use the built-in Administrator or an elevated session." }
  # ---------- server role ----------
  $cs   = Get-CimInstance Win32_ComputerSystem
  $os   = Get-CimInstance Win32_OperatingSystem
  $isDC = $cs.DomainRole -ge 4
  $isCA = [bool](Get-Service CertSvc -ErrorAction SilentlyContinue)
  $shares = @(Get-SmbShare -ErrorAction SilentlyContinue | Where-Object { -not $_.Special })
  Out-Row 'Server' '' 'OS' "$($os.Caption) build $($os.BuildNumber)" '' 'INFO'
  Out-Row 'Server' '' 'Domain / workgroup' $(if ($cs.PartOfDomain) { "Domain: $($cs.Domain)" } else { "Workgroup: $($cs.Workgroup)" }) '' 'INFO'
  Out-Row 'Server' '' 'Domain controller' $isDC '' 'INFO'
  Out-Row 'Server' '' 'Certificate Authority (CertSvc)' $isCA '' 'INFO'
  Out-Row 'Server' '' 'Non-default SMB shares' $(if ($shares) { ($shares | ForEach-Object { "$($_.Name)=$($_.Path)" }) -join '; ' } else { 'none' }) '' 'INFO'

  # ---------- effective audit policy (what Windows really uses, whatever the source) ----------
  $raw = @(auditpol /get /category:* /r 2>&1)
  if ($LASTEXITCODE -ne 0) { throw "auditpol failed (is the login a local administrator?): $($raw -join ' ')" }
  $ap = @{}
  $raw | Where-Object { "$_".Trim() } | ConvertFrom-Csv | ForEach-Object { $ap[$_.'Subcategory GUID'.ToUpper()] = $_ }
  $known = 'No Auditing', 'Success', 'Failure', 'Success and Failure'
  function Out-Aud($cat, $ids, $guid, $need, $role = $true) {
    $r = $ap["{$guid-69AE-11D9-BED3-505054503030}"]
    $exp = @{ S = 'Success'; F = 'Failure'; SF = 'Success and Failure' }[$need]
    if (-not $r) { Out-Row $cat $ids "Audit subcategory {$guid}" 'not found in auditpol output' $exp 'ERROR'; return }
    $v = $r.'Inclusion Setting'
    $check = "Audit: $($r.Subcategory)"
    if (-not $role) { Out-Row $cat $ids $check $v $exp 'N/A'; return }
    if ($known -notcontains $v) { Out-Row $cat $ids $check $v $exp 'REVIEW'; return }
    $s = $v -match 'Success'; $f = $v -match 'Failure'
    $ok = switch ($need) { 'S' { $s } 'F' { $f } 'SF' { $s -and $f } }
    Out-Row $cat $ids $check $v $exp $(if ($ok) { 'OK' } else { 'MISSING' })
  }
  $lsa = Get-RegVal 'HKLM:\SYSTEM\CurrentControlSet\Control\Lsa' 'SCENoApplyLegacyAuditPolicy'
  Out-Row 'Audit base' '' 'Force subcategory settings to override category (SCENoApplyLegacyAuditPolicy)' $(if ($null -eq $lsa) { 'not set' } else { $lsa }) '1' $(if ("$lsa" -eq '1') { 'OK' } else { 'REVIEW' })
  $lgpo = 'C:\Windows\System32\GroupPolicy\Machine\Microsoft\Windows NT\Audit\audit.csv'
  Out-Row 'Audit base' '' 'Local Group Policy advanced audit file (audit.csv)' $(if (Test-Path $lgpo) { 'present' } else { 'not present' }) '' 'INFO'

  # 1) 4688 Process creation + command line
  Out-Aud 'Process Creation' '4688' '0CCE922B' 'S'
  $cmd = Get-RegVal 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\System\Audit' 'ProcessCreationIncludeCmdLine_Enabled'
  Out-Row 'Process Creation' '4688' 'Include command line in process creation events' $(if ($null -eq $cmd) { 'not set' } else { $cmd }) '1' $(if ("$cmd" -eq '1') { 'OK' } else { 'MISSING' })
  try {
    $e = Get-Last 'Security' 4688
    if ($e) { $cl = Get-Data $e 'CommandLine'; Out-Row 'Process Creation' '4688' 'Latest 4688 has CommandLine filled' $(if ($cl) { "yes ($($e.TimeCreated.ToString('yyyy-MM-dd HH:mm')))" } else { "empty ($($e.TimeCreated.ToString('yyyy-MM-dd HH:mm')))" }) 'yes' $(if ($cl) { 'OK' } else { 'MISSING' }) }
    else { Out-Row 'Process Creation' '4688' 'Latest 4688 has CommandLine filled' 'no 4688 in log' 'yes' 'NONE' }
  } catch { Out-Row 'Process Creation' '4688' 'Latest 4688 has CommandLine filled' $_.Exception.Message '' 'ERROR' }

  # 2) 4656 / 4663 File and registry object access (also needs SACLs on the objects)
  Out-Aud 'File/Registry Audit' '4656,4663' '0CCE921D' 'S'
  Out-Aud 'File/Registry Audit' '4656,4663' '0CCE921E' 'S'
  foreach ($t in 'File', 'Key') {
    $g = (@(auditpol /resourceSACL /type:$t /view 2>&1) | Where-Object { "$_".Trim() }) -join ' '
    Out-Row 'File/Registry Audit' '4656,4663' "Global object access SACL ($t)" $g '' 'INFO'
  }
  foreach ($sh in $shares) {
    try { $n = @((Get-Acl -LiteralPath $sh.Path -Audit).GetAuditRules($true, $true, [System.Security.Principal.NTAccount])).Count
          Out-Row 'File/Registry Audit' '4656,4663' "Audit entries (SACL) on share folder $($sh.Path)" $n 'at least 1 on sensitive folders' $(if ($n -gt 0) { 'INFO' } else { 'REVIEW' }) }
    catch { Out-Row 'File/Registry Audit' '4656,4663' "Audit entries (SACL) on share folder $($sh.Path)" $_.Exception.Message '' 'ERROR' }
  }
  Out-Seen 'File/Registry Audit' 'Security' 4656
  Out-Seen 'File/Registry Audit' 'Security' 4663

  # 3) 5145 Detailed file share
  Out-Aud 'Detailed File Share' '5145' '0CCE9244' 'S'
  Out-Seen 'Detailed File Share' 'Security' 5145

  # 4) 4697 / 7045 Service installation (7045 is always written to System by Service Control Manager)
  Out-Aud 'Service Installation' '4697' '0CCE9211' 'S'
  Out-Seen 'Service Installation' 'Security' 4697
  Out-Seen 'Service Installation' 'System' 7045

  # 5) 4769 / 4771 Kerberos (domain controllers only)
  Out-Aud 'Kerberos (DC)' '4769' '0CCE9240' 'SF' $isDC
  Out-Aud 'Kerberos (DC)' '4771' '0CCE9242' 'F'  $isDC
  if ($isDC) {
    Out-Seen 'Kerberos (DC)' 'Security' 4769
    try {
      $k = @(Get-WinEvent -FilterHashtable @{ LogName = 'Security'; Id = 4771 } -MaxEvents 500 -ErrorAction Stop)
      $codes = ($k | ForEach-Object { Get-Data $_ 'Status' } | Group-Object | ForEach-Object { "$($_.Name) x$($_.Count)" }) -join ', '
      Out-Row 'Kerberos (DC)' '4771' 'Failure codes in last 500 x 4771' $codes 'evidence only (is 0x10 present?)' $(if ($codes -match '0x10\b') { 'SEEN' } else { 'NONE' })
    } catch { if ($_.FullyQualifiedErrorId -like 'NoMatchingEventsFound*') { Out-Row 'Kerberos (DC)' '4771' 'Failure codes in last 500 x 4771' 'no 4771 in log' 'evidence only' 'NONE' } else { Out-Row 'Kerberos (DC)' '4771' 'Failure codes' $_.Exception.Message '' 'ERROR' } }
  }

  # 6) 5136 Directory service changes (domain controllers only; RBCD attribute SACL must be checked in AD)
  Out-Aud 'Directory Changes (DC)' '5136' '0CCE923C' 'S' $isDC
  if ($isDC) {
    Out-Seen 'Directory Changes (DC)' 'Security' 5136
    Out-Row 'Directory Changes (DC)' '5136' 'SACL for msDS-AllowedToActOnBehalfOfOtherIdentity on AD objects' 'not checked by this script' 'audit entry present' 'REVIEW'
  }

  # 7) 2889 LDAP interface diagnostics (domain controllers only)
  if ($isDC) {
    $ld = Get-RegVal 'HKLM:\SYSTEM\CurrentControlSet\Services\NTDS\Diagnostics' '16 LDAP Interface Events'
    Out-Row 'LDAP Bind (DC)' '2889' 'NTDS Diagnostics "16 LDAP Interface Events"' $(if ($null -eq $ld) { 'not set' } else { $ld }) '2 or higher' $(if ($ld -ge 2) { 'OK' } else { 'MISSING' })
    Out-Seen 'LDAP Bind (DC)' 'Directory Service' 2889
  } else { Out-Row 'LDAP Bind (DC)' '2889' 'NTDS Diagnostics "16 LDAP Interface Events"' 'not a domain controller' '2 or higher' 'N/A' }

  # 8) 4886 / 4887 / 4888 Certification services (CA servers only)
  Out-Aud 'Certification Services (CA)' '4886,4887,4888' '0CCE9221' 'SF' $isCA
  if ($isCA) {
    $act = Get-RegVal 'HKLM:\SYSTEM\CurrentControlSet\Services\CertSvc\Configuration' 'Active'
    $af  = if ($act) { Get-RegVal "HKLM:\SYSTEM\CurrentControlSet\Services\CertSvc\Configuration\$act" 'AuditFilter' }
    Out-Row 'Certification Services (CA)' '4886,4887,4888' "CA '$act' AuditFilter" $(if ($null -eq $af) { 'not set' } else { $af }) '127' $(if ("$af" -eq '127') { 'OK' } else { 'MISSING' })
    foreach ($i in 4886, 4887, 4888) { Out-Seen 'Certification Services (CA)' 'Security' $i }
  }

  # ---------- event logs ----------
  foreach ($l in 'Security', 'System') {
    try {
      $li = Get-WinEvent -ListLog $l
      $old = (Get-WinEvent -LogName $l -MaxEvents 1 -Oldest -ErrorAction SilentlyContinue).TimeCreated
      Out-Row 'Event log' '' "$l log" ("enabled=$($li.IsEnabled); max=$([math]::Round($li.MaximumSizeInBytes/1MB)) MB; mode=$($li.LogMode); records=$($li.RecordCount); oldest=" + $(if ($old) { $old.ToString('yyyy-MM-dd HH:mm') } else { 'n/a' })) 'enabled' $(if ($li.IsEnabled) { 'INFO' } else { 'MISSING' })
    } catch { Out-Row 'Event log' '' "$l log" $_.Exception.Message '' 'ERROR' }
  }

  # ---------- Splunk Universal Forwarder (effective config from btool) ----------
  $svc = Get-CimInstance Win32_Service -Filter "Name='SplunkForwarder'"
  if (-not $svc) { Out-Row 'Splunk' '' 'SplunkForwarder service' 'not installed' 'installed, running' 'MISSING' }
  else {
    Out-Row 'Splunk' '' 'SplunkForwarder service' "$($svc.State) / $($svc.StartMode)" 'Running / Auto' $(if ($svc.State -eq 'Running') { 'OK' } else { 'MISSING' })
    $exe = Join-Path (Split-Path ($svc.PathName -replace '^"?([^"]+?\.exe).*$', '$1')) 'splunk.exe'
    if (-not (Test-Path $exe)) { Out-Row 'Splunk' '' 'splunk.exe' "not found: $exe" '' 'ERROR' }
    else {
      foreach ($c in @('outputs list tcpout', 'deploymentclient list target-broker:deploymentServer')) {
        $o = @(& $exe btool $c.Split(' ') 2>&1) | Where-Object { "$_" -match '^\s*(server|targetUri)\s*=' }
        Out-Row 'Splunk' '' "btool $c" $(if ($o) { ($o | ForEach-Object { "$_".Trim() }) -join '; ' } else { 'not set' }) '' 'INFO'
      }
      $lines = @(& $exe btool inputs list --debug 2>&1)
      $st = [ordered]@{}; $cur = $null
      foreach ($ln in $lines) {
        if ("$ln" -match '^(?<f>.+?\.conf)\s+(?<r>.*)$') {
          $r = $Matches.r.Trim(); $f = $Matches.f
          if ($r -match '^\[(?<s>.+)\]$') { $cur = $Matches.s; if ($cur -match '^WinEventLog://') { $st[$cur] = [ordered]@{} } }
          elseif ($cur -and $st.Contains($cur) -and $r -match '^(?<k>[^=]+?)\s*=\s*(?<v>.*)$') { $st[$cur][$Matches.k] = "$($Matches.v)  [$f]" }
        }
      }
      $need = @('Security', 'System'); if ($isDC) { $need += 'Directory Service' }
      $ids = @{ Security = '4688 4656 4663 5145 4697 4769 4771 5136 4886 4887 4888'; System = '7045'; 'Directory Service' = '2889' }
      foreach ($n in $need) {
        $s = $st["WinEventLog://$n"]
        if (-not $s) { Out-Row 'Splunk' $ids[$n] "[WinEventLog://$n] input" 'stanza not found' 'present, disabled = 0' 'MISSING'; continue }
        $d = ("$($s['disabled'])" -split '\s+\[')[0]
        Out-Row 'Splunk' $ids[$n] "[WinEventLog://$n] disabled" $s['disabled'] '0 / false' $(if ($d -match '^(0|false)$') { 'OK' } else { 'MISSING' })
        Out-Row 'Splunk' $ids[$n] "[WinEventLog://$n] index" $s['index'] '' 'INFO'
        foreach ($k in @($s.Keys | Where-Object { $_ -match '^(blacklist|whitelist)' })) {
          $v = $s[$k]; $hit = @($ids[$n].Split(' ') | Where-Object { $v -match "(?<!\d)$_(?!\d)" })
          $note = if ($k -like 'whitelist*') { 'REVIEW' } elseif ($hit) { 'REVIEW' } else { 'INFO' }
          Out-Row 'Splunk' $ids[$n] "[WinEventLog://$n] $k$(if ($hit) { " (mentions $($hit -join ','))" })" $v 'must not drop the required IDs' $note
        }
      }
    }
  }
  'SIEM-DONE'
} catch { 'ERROR|' + ("$($_.Exception.Message)" -replace '[\r\n]+', ' ') }
'@

function Convert-SiemRows([string]$Server, [string[]]$Out) {
  @($Out | Where-Object { $_ -like 'ROW|*' } | ForEach-Object { $p = $_ -split '\|'
    [pscustomobject]@{ Server = $Server; Category = $p[1]; EventIDs = $p[2]; Check = $p[3]; Current = $p[4]; Expected = $p[5]; Status = $p[6] } })
}
function Show-SiemRows([string]$Server, $Rows, [string[]]$Out) {
  "`n===== $Server ====="
  $Out | Where-Object { $_ -like 'ERROR|*' }
  ($Rows | Format-Table Status, EventIDs, Check, @{ n = 'Current'; e = { $c = "$($_.Current)"; if ($c.Length -gt 80) { $c.Substring(0, 77) + '...' } else { $c } } }, Expected -AutoSize -Wrap | Out-String -Width 250).TrimEnd()
  ($Rows | Group-Object Status | ForEach-Object { "$($_.Name): $($_.Count)" }) -join '   '
}
function Invoke-SiemVM([string]$Name) {
  if (-not (Test-Path $ListFile)) { throw "$ListFile not found." }
  if (-not (Test-Path $CredFile)) { throw "$CredFile not found." }
  if (-not ($global:DefaultVIServers | Where-Object { $_.IsConnected })) { throw 'Not connected to vCenter. Connect first, then run this again.' }
  $vm = @(Get-VM -Name $Name -ErrorAction SilentlyContinue)
  if ($vm.Count -ne 1) { throw "$Name : found $($vm.Count) VMs in vCenter (expected 1)." }
  $cred = Import-Clixml $CredFile
  $f = "$Work\siem-worker.txt"; $Worker | Set-Content $f -Encoding UTF8
  Invoke-VMScript -VM $vm[0] -GuestCredential $cred -ScriptType Powershell -ScriptText 'New-Item -ItemType Directory C:\temp\SiemAudit -Force | Out-Null' -ErrorAction Stop | Out-Null
  Copy-VMGuestFile -VM $vm[0] -Source $f -Destination 'C:\temp\SiemAudit\' -LocalToGuest -GuestCredential $cred -Force -ErrorAction Stop
  $run = "& ([scriptblock]::Create((Get-Content 'C:\temp\SiemAudit\siem-worker.txt' -Raw)))"
  "$((Invoke-VMScript -VM $vm[0] -GuestCredential $cred -ScriptType Powershell -ScriptText $run -ErrorAction Stop).ScriptOutput)" -split "`r?`n"
}
function Test-Siem([string[]]$Name) {
  if (-not $Name) { $Name = @(Get-Content $ListFile | ForEach-Object { $_.Trim() } | Where-Object { $_ } | Select-Object -Unique) }
  $all = @()
  foreach ($n in $Name) {
    try {
      $out = Invoke-SiemVM $n
      if ($out -notcontains 'SIEM-DONE') { throw "did not finish. Output: $($out -join ' ')" }
      $rows = Convert-SiemRows $n $out; $all += $rows
      Show-SiemRows $n $rows $out
    } catch { "`n===== $n =====`nFAILED: $($_.Exception.Message)"; $all += [pscustomobject]@{ Server = $n; Category = 'Run'; EventIDs = ''; Check = 'Script run'; Current = $_.Exception.Message; Expected = ''; Status = 'ERROR' } }
  }
  $csv = "$Work\SIEM_Audit_$(if ($Name.Count -eq 1) { $Name[0] } else { 'ALL' })_$(Get-Date -f yyyyMMdd_HHmmss).csv"
  $all | Export-Csv $csv -NoTypeInformation
  if ($Name.Count -gt 1) {
    "`n===== SUMMARY ====="
    ($all | Group-Object Server | ForEach-Object { $g = $_.Group
      [pscustomobject]@{ Server = $_.Name; OK = @($g | ? Status -eq 'OK').Count; MISSING = @($g | ? Status -eq 'MISSING').Count; REVIEW = @($g | ? Status -eq 'REVIEW').Count; ERROR = @($g | ? Status -eq 'ERROR').Count } } | Format-Table -AutoSize | Out-String).TrimEnd()
  }
  "Saved: $csv"
}
function Test-SiemLocal {
  $out = @(& ([scriptblock]::Create($Worker)))
  $rows = Convert-SiemRows $env:COMPUTERNAME $out
  Show-SiemRows $env:COMPUTERNAME $rows $out
  $csv = "$Work\SIEM_Audit_$($env:COMPUTERNAME)_$(Get-Date -f yyyyMMdd_HHmmss).csv"; $rows | Export-Csv $csv -NoTypeInformation; "Saved: $csv"
}
"SIEM check commands loaded (read-only). Nothing has been changed."
