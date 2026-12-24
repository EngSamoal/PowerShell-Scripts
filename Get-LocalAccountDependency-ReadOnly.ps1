#Requires -Version 5.1
<#
.SYNOPSIS
    READ-ONLY inventory of local user accounts and what depends on them on Windows servers.

.DESCRIPTION
    Lists every local account (status, groups, admin rights) and looks for anything using it:
      - Windows services, scheduled tasks, IIS application pools / virtual directories / anonymous identity
      - running processes, DCOM / COM+ identities, automatic logon, SMB share permissions
      - Security log activity (4624 logon, 4625 failed logon, 4648 explicit credentials)
      - account names mentioned in application configuration files and scripts

    Changes nothing on the assessed servers: no account, service, task, registry or configuration
    write, and no service is started. The only files written are the reports, on the machine where
    the script is run. Expect some CPU and disk reads while the event log and config files are read.

    Passwords are never read into the report. For config files only the path and line numbers are
    reported, never the text. Service and task arguments are never reported.

    Evidence strength:
      Verified  - the account is configured as the identity of this item
      Observed  - the account was seen active (process, logon), but the consuming application may be unknown
      Possible  - the name appears in a file or is not qualified; a person must confirm it

    Two sets of reports are written:
      LocalAccountDependency_*          - CONFIDENTIAL: real account names, with a Fake Name column (the key)
      LocalAccountDependency_*_SHARE    - fake names only (A, B, C ...), for sending to others
    The SHARE set still shows server names, IP addresses, application names and the owner contact.
    Fake names are assigned per run, so assess all servers in one run and share files from that run.

    The script never declares an account safe to remove. That needs the owner's confirmation.

.PARAMETER ComputerName
    Servers to assess over WinRM. Leave out to assess the local server.
.PARAMETER Days
    How far back to read the Security log. Default 90.
.PARAMETER MaxEvents
    Most events read per event ID. If reached, the check is reported as Partial. Default 20000.
.PARAMETER ConfigPath
    Extra application folders (local to each server) to search for account names. IIS site folders
    and folders of third-party services and task programs are searched automatically.
.PARAMETER SkipConfigScan
    Do not search configuration files (reported as Not Checked).
.PARAMETER OwnerContact
    Who has to confirm ownership. Printed in the owner column.
.PARAMETER OutputPath
    Report folder. Default .\LocalAccount_Reports next to this script.

.EXAMPLE
    .\Get-LocalAccountDependency-ReadOnly.ps1
.EXAMPLE
    .\Get-LocalAccountDependency-ReadOnly.ps1 -ComputerName SRV01,SRV02 -ConfigPath 'D:\Apps' -OwnerContact 'Name, Team'
#>
[CmdletBinding()]
param(
    [string[]]$ComputerName,
    [ValidateRange(1,3650)][int]$Days = 90,
    [ValidateRange(100,1000000)][int]$MaxEvents = 20000,
    [string[]]$ConfigPath = @(),
    [switch]$SkipConfigScan,
    [string]$OwnerContact = 'IT Assets Systems Operations',
    [string]$OutputPath
)

$ScriptBuild = '2026-12-24-04'
Write-Host "Get-LocalAccountDependency-ReadOnly.ps1 - build $ScriptBuild" -ForegroundColor Magenta
Write-Host 'READ-ONLY: nothing is changed on the assessed servers.' -ForegroundColor Yellow

# Runs on each server. Emits flat records only, so results survive WinRM serialization unchanged.
$Collector = {
    param([int]$Days, [int]$MaxEvents, [string[]]$ConfigPath, [bool]$SkipConfigScan)
    $ProgressPreference = 'SilentlyContinue'
    $me = $env:COMPUTERNAME

    function Cover($Check, $Status, $Detail) {
        [pscustomobject]@{ Rec='Coverage'; Server=$me; Check=$Check; Status=$Status; Detail=[string]$Detail }
    }
    function Stamp($d) { if ($d) { ([datetime]$d).ToString('yyyy-MM-dd HH:mm') } else { '' } }

    # --- Preconditions: without these an empty result would look like "no dependency"
    $elevated = $false
    try { $elevated = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator) } catch { }
    if (-not $elevated) { Cover 'Preconditions' 'Failed' 'Not running as administrator. Nothing was assessed. Use an elevated PowerShell.'; return }
    if ([Environment]::Is64BitOperatingSystem -and -not [Environment]::Is64BitProcess) { Cover 'Preconditions' 'Failed' '32-bit PowerShell on a 64-bit server. Nothing was assessed. Use 64-bit PowerShell.'; return }
    try {
        $cs = Get-CimInstance Win32_ComputerSystem -ErrorAction Stop
        $os = Get-CimInstance Win32_OperatingSystem -ErrorAction Stop
    } catch { Cover 'Preconditions' 'Failed' "WMI/CIM unavailable: $($_.Exception.Message)"; return }
    [pscustomobject]@{ Rec='Server'; Server=$me; OS=$os.Caption; Domain=$cs.Domain; LastBoot=(Stamp $os.LastBootUpTime); Collected=(Stamp (Get-Date)); RunAs="$env:USERDOMAIN\$env:USERNAME" }
    if ($cs.DomainRole -ge 4) { Cover 'Local accounts' 'Not Applicable' 'Domain controller: it has no local accounts, only domain accounts.'; return }

    # --- Local accounts
    try { $raw = @(Get-CimInstance Win32_UserAccount -Filter 'LocalAccount=True' -ErrorAction Stop) }
    catch { Cover 'Local accounts' 'Failed' $_.Exception.Message; return }
    $byName = @{}; $bySid = @{}
    foreach ($u in $raw) { $byName[$u.Name] = $u; $bySid[$u.SID] = $u }

    function Get-MemberSids([string]$GroupName) {
        $g = [ADSI]"WinNT://$env:COMPUTERNAME/$GroupName,group"
        foreach ($m in @($g.psbase.Invoke('Members'))) {
            $b = $m.GetType().InvokeMember('objectSid', 'GetProperty', $null, $m, $null)
            (New-Object Security.Principal.SecurityIdentifier([byte[]]$b, 0)).Value
        }
    }
    $groupsOf = @{}; $admins = @{}; $groupErr = @()
    try {
        foreach ($g in @(Get-CimInstance Win32_Group -Filter 'LocalAccount=True' -ErrorAction Stop)) {
            try {
                foreach ($sid in @(Get-MemberSids $g.Name)) {
                    if (-not $bySid.ContainsKey($sid)) { continue }
                    $groupsOf[$sid] = @($groupsOf[$sid] | Where-Object { $_ }) + $g.Name
                    if ($g.SID -eq 'S-1-5-32-544') { $admins[$sid] = $true }
                }
            } catch { $groupErr += "$($g.Name): $($_.Exception.Message)" }
        }
    } catch { $groupErr += $_.Exception.Message }
    if ($groupErr) { Cover 'Group membership' 'Partial' ($groupErr -join ' | ') } else { Cover 'Group membership' 'Complete' 'All local groups read.' }

    $logonErr = @()
    foreach ($u in $raw) {
        $last = ''; $pwSet = ''
        try {
            if (Get-Command Get-LocalUser -ErrorAction SilentlyContinue) {
                $lu = Get-LocalUser -SID $u.SID -ErrorAction Stop
                $last = Stamp $lu.LastLogon; $pwSet = Stamp $lu.PasswordLastSet
            } else {
                $au = [ADSI]"WinNT://$env:COMPUTERNAME/$($u.Name),user"
                try { $last = Stamp $au.LastLogin.Value } catch { }   # throws when the account never logged on
                $pwSet = Stamp (Get-Date).AddSeconds(-[double]$au.PasswordAge.Value)
            }
        } catch { $last = 'Unable to Check'; $pwSet = 'Unable to Check'; $logonErr += "$($u.Name): $($_.Exception.Message)" }
        $desc = [string]$u.Description
        if ($desc -match '(?i)pass|pwd|secret|\bpw\b') { $desc = '[hidden: description may contain a credential]' }
        $grp = @($groupsOf[$u.SID] | Where-Object { $_ }) -join '; '
        if (-not $grp) { $grp = $(if ($groupErr) { 'Unable to Check fully' } else { 'None' }) }
        $isAdmin = $(if ($admins[$u.SID]) { 'Yes' } elseif ($groupErr) { 'Unable to Check fully' } else { 'No' })
        [pscustomobject]@{ Rec='Account'; Server=$me; Account=$u.Name; Sid=$u.SID; Enabled=(-not $u.Disabled); Locked=[bool]$u.Lockout
            Groups=$grp; IsAdmin=$isAdmin; LastLogon=$last; PasswordLastSet=$pwSet; PasswordExpires=[bool]$u.PasswordExpires; Description=$desc }
    }
    if ($logonErr) { Cover 'Local accounts' 'Partial' ("$($raw.Count) accounts; last logon unreadable for: " + ($logonErr -join ' | ')) } else { Cover 'Local accounts' 'Complete' "$($raw.Count) accounts." }

    # --- Map any identity string to a local account
    function Resolve-Id([string]$Id) {
        $r = @{ Scope='Other'; Name=$Id; Bare=$false }
        if (-not $Id) { $r.Scope = 'BuiltIn'; return $r }
        if ($Id -match '^S-1-') {
            if ($bySid.ContainsKey($Id)) { $r.Scope = 'Local'; $r.Name = $bySid[$Id].Name }
            elseif ($Id -notmatch '^S-1-5-21-') { $r.Scope = 'BuiltIn' }
            elseif ($raw.Count -and $Id.StartsWith(($raw[0].SID -replace '-\d+$', '-'))) { $r.Scope = 'LocalMissing' }
            return $r
        }
        if ($Id -match '^(?i)(LocalSystem|SYSTEM|LOCAL ?SERVICE|NETWORK ?SERVICE|IUSR|INTERACTIVE|Interactive User|Launching User|ApplicationPoolIdentity)$' -or $Id -match '^(?i)(NT AUTHORITY|NT SERVICE|IIS APPPOOL|BUILTIN|NT VIRTUAL MACHINE|Font Driver Host|Window Manager)\\') { $r.Scope = 'BuiltIn'; return $r }
        if ($Id -match '^([^\\]+)\\(.+)$') {
            $dom = $Matches[1]; $nm = $Matches[2]
            if ($dom -eq '.' -or $dom -eq $me) {
                $r.Name = $nm
                $r.Scope = $(if ($byName.ContainsKey($nm)) { 'Local' } else { 'LocalMissing' })
                if ($r.Scope -eq 'Local') { $r.Name = $byName[$nm].Name }
            }
            return $r
        }
        if ($byName.ContainsKey($Id)) { $r.Scope = 'Local'; $r.Name = $byName[$Id].Name; $r.Bare = $true }
        $r
    }
    function Evidence($Id, $Type, $Item, $App, $State, $Detail, $Source, $Strength = 'Verified') {
        $r = Resolve-Id $Id
        if ($r.Scope -eq 'BuiltIn') { return }
        if ($r.Bare -and $Strength -eq 'Verified') { $Strength = 'Possible'; $Detail = "$Detail Name has no computer or domain prefix, so it could be a domain account." }
        [pscustomobject]@{ Rec='Evidence'; Server=$me; Scope=$r.Scope; Account=$r.Name; Type=$Type; Item=$Item; Application=$App
            State=[string]$State; Strength=$Strength; Detail=([string]$Detail).Trim(); Source=$Source }
    }
    function Get-Exe([string]$Cmd) {
        $Cmd = [Environment]::ExpandEnvironmentVariables($Cmd).Trim()
        if ($Cmd -match '^"([^"]+)"') { $Matches[1] } elseif ($Cmd -match '^(?i)(.+?\.(exe|bat|cmd|ps1|vbs))(\s|$)') { $Matches[1] } else { ($Cmd -split '\s')[0] }
    }
    function Get-AppName([string]$Exe, [string]$Fallback) {
        try { $v = (Get-Item -LiteralPath $Exe -ErrorAction Stop).VersionInfo
            if ($v.ProductName) { return ("$($v.ProductName)" + $(if ($v.CompanyName) { " ($($v.CompanyName))" })).Trim() } } catch { }
        $Fallback
    }
    # Report that an argument list mentions an account, never the arguments themselves
    function Test-Mentions([string]$Text, [string]$Name) { $Text -match ('(?i)(?<![\w.-])' + [regex]::Escape($Name) + '(?![\w-])') }
    $roots = New-Object System.Collections.Generic.List[string]
    foreach ($p in $ConfigPath) { if ($p) { $roots.Add($p) } }

    # --- Services
    $svcs = @()
    try {
        $svcs = @(Get-CimInstance Win32_Service -ErrorAction Stop)
        foreach ($s in $svcs) {
            $exe = Get-Exe $s.PathName
            if ($exe -match '\\' -and $exe -notlike "$env:windir\*") { $roots.Add(($exe -replace '\\[^\\]+$', '')) }
            Evidence $s.StartName 'Windows service' $s.Name (Get-AppName $exe $s.DisplayName) "$($s.State), start mode $($s.StartMode)" "Display name: $($s.DisplayName). Program: $exe" 'Win32_Service.StartName'
        }
        Cover 'Windows services' 'Complete' "$($svcs.Count) services."
    } catch { Cover 'Windows services' 'Failed' $_.Exception.Message }

    # --- Scheduled tasks
    try {
        $tasks = @(Get-ScheduledTask -ErrorAction Stop); $taskErr = 0
        foreach ($t in $tasks) {
            $full = "$($t.TaskPath)$($t.TaskName)"
            $exes = @($t.Actions | Where-Object { $_.Execute } | ForEach-Object { Get-Exe $_.Execute })
            foreach ($e in $exes) { if ($e -match '\\' -and $e -notlike "$env:windir\*") { $roots.Add(($e -replace '\\[^\\]+$', '')) } }
            $argText = @($t.Actions | ForEach-Object { $_.Arguments }) -join ' '
            foreach ($n in $byName.Keys) {
                if ($argText -and $n.Length -ge 3 -and (Test-Mentions $argText $n)) {
                    Evidence "$me\$n" 'Task arguments' $full ($exes -join '; ') $t.State 'Account name appears in the task arguments (text not shown).' 'Get-ScheduledTask Actions' 'Possible'
                }
            }
            $id = [string]$t.Principal.UserId
            if ((Resolve-Id $id).Scope -eq 'BuiltIn') { continue }
            # Get-ScheduledTask drops the domain, so take the stored identity from the task XML
            try {
                $x = [xml](Export-ScheduledTask -TaskName $t.TaskName -TaskPath $t.TaskPath -ErrorAction Stop)
                $xid = [string]$x.Task.Principals.Principal.UserId; if ($xid) { $id = $xid }
            } catch { $taskErr++ }
            $lastRun = ''; try { $lastRun = Stamp (Get-ScheduledTaskInfo -TaskName $t.TaskName -TaskPath $t.TaskPath -ErrorAction Stop).LastRunTime } catch { $lastRun = 'Unable to Check' }
            Evidence $id 'Scheduled task' $full ($exes -join '; ') $t.State "Logon type: $($t.Principal.LogonType). Last run: $lastRun." 'Export-ScheduledTask principal'
        }
        if ($taskErr) { Cover 'Scheduled tasks' 'Partial' "$($tasks.Count) tasks; identity of $taskErr could not be confirmed from the task XML." } else { Cover 'Scheduled tasks' 'Complete' "$($tasks.Count) tasks." }
    } catch { Cover 'Scheduled tasks' 'Failed' $_.Exception.Message }

    # --- IIS (configuration file read directly; password attributes are never touched)
    $iisDir = Join-Path $env:windir 'System32\inetsrv\config'
    $ahc = Join-Path $iisDir 'applicationHost.config'
    try {
        if (-not (Test-Path -LiteralPath $ahc -ErrorAction Stop)) { Cover 'IIS' 'Not Applicable' 'IIS configuration not present.' }
        else {
            $redir = Join-Path $iisDir 'redirection.config'; $shared = $false
            if (Test-Path -LiteralPath $redir) { $rx = [xml](Get-Content -LiteralPath $redir -Raw -ErrorAction Stop); $rn = $rx.SelectSingleNode('//configurationRedirection'); $shared = ($rn -and $rn.GetAttribute('enabled') -eq 'true') }
            $ax = [xml](Get-Content -LiteralPath $ahc -Raw -ErrorAction Stop)
            $defPm = $ax.SelectSingleNode('//applicationPools/applicationPoolDefaults/processModel')
            $defApp = $ax.SelectSingleNode('//sites/applicationDefaults')
            $poolApps = @{}
            foreach ($a in $ax.SelectNodes('//sites/site/application')) {
                $pool = $a.GetAttribute('applicationPool'); if (-not $pool -and $defApp) { $pool = $defApp.GetAttribute('applicationPool') }; if (-not $pool) { $pool = 'DefaultAppPool' }
                $poolApps[$pool] = @($poolApps[$pool] | Where-Object { $_ }) + ($a.ParentNode.GetAttribute('name') + $a.GetAttribute('path'))
                foreach ($v in $a.SelectNodes('virtualDirectory')) {
                    $phys = [Environment]::ExpandEnvironmentVariables($v.GetAttribute('physicalPath')); if ($phys) { $roots.Add($phys) }
                    $vu = $v.GetAttribute('userName')
                    if ($vu) { Evidence $vu 'IIS virtual directory' ($a.ParentNode.GetAttribute('name') + $a.GetAttribute('path') + ' ' + $v.GetAttribute('path')) 'IIS' 'Configured' "Connect-as identity for $phys." 'applicationHost.config' }
                }
            }
            $pools = @($ax.SelectNodes('//applicationPools/add'))
            foreach ($p in $pools) {
                $pm = $p.SelectSingleNode('processModel'); $type = ''; $pu = ''
                if ($pm) { $type = $pm.GetAttribute('identityType'); $pu = $pm.GetAttribute('userName') }
                if ($defPm) { if (-not $type) { $type = $defPm.GetAttribute('identityType') }; if (-not $pu) { $pu = $defPm.GetAttribute('userName') } }
                if ($type -ne 'SpecificUser' -or -not $pu) { continue }
                $apps = @($poolApps[$p.GetAttribute('name')] | Where-Object { $_ }) -join '; '
                Evidence $pu 'IIS application pool' $p.GetAttribute('name') $(if ($apps) { $apps } else { 'No site assigned' }) $(if ($p.GetAttribute('autoStart') -eq 'false') { 'Auto start off' } else { 'Configured' }) 'Application pool identity.' 'applicationHost.config'
            }
            foreach ($n in $ax.SelectNodes('//anonymousAuthentication[@userName!=""]')) {
                $loc = $n.SelectSingleNode('ancestor::location'); $where = $(if ($loc) { $loc.GetAttribute('path') } else { 'Server default' })
                Evidence $n.GetAttribute('userName') 'IIS anonymous identity' $where 'IIS' $(if ($n.GetAttribute('enabled') -eq 'false') { 'Disabled' } else { 'Configured' }) 'Anonymous authentication user.' 'applicationHost.config'
            }
            if ($shared) { Cover 'IIS' 'Partial' 'Shared configuration is enabled: the live settings are in another location that was not read.' } else { Cover 'IIS' 'Complete' "$($pools.Count) application pools." }
        }
    } catch { Cover 'IIS' 'Failed' $_.Exception.Message }

    # --- Running processes
    try {
        $noOwner = 0; $seen = @{}
        foreach ($p in @(Get-CimInstance Win32_Process -ErrorAction Stop)) {
            $sid = $null; try { $sid = (Invoke-CimMethod -InputObject $p -MethodName GetOwnerSid -ErrorAction Stop).Sid } catch { }
            if (-not $sid) { if ($p.ProcessId -gt 4) { $noOwner++ }; continue }
            if ($bySid.ContainsKey($sid)) { $k = "$sid|$($p.Name)|$($p.ExecutablePath)"; $seen[$k] = 1 + [int]$seen[$k] }
        }
        foreach ($k in $seen.Keys) {
            $sid, $n, $path = $k -split '\|', 3
            Evidence $sid 'Running process' $n (Get-AppName $path $n) "$($seen[$k]) running" "Program: $path" 'Win32_Process.GetOwnerSid' 'Observed'
        }
        Cover 'Running processes' 'Complete' "Snapshot at collection time only. Owner unreadable for $noOwner process(es) (protected or ended)."
    } catch { Cover 'Running processes' 'Failed' $_.Exception.Message }

    # --- DCOM, COM+, automatic logon, shares
    try {
        foreach ($k in @(Get-ChildItem 'Registry::HKEY_LOCAL_MACHINE\SOFTWARE\Classes\AppID' -ErrorAction Stop)) {
            $ra = $k.GetValue('RunAs'); if ($ra) { $nm = $k.GetValue(''); if (-not $nm) { $nm = $k.PSChildName }; Evidence $ra 'DCOM application' $nm $nm 'Configured' "AppID $($k.PSChildName)" 'AppID RunAs' }
        }
        Cover 'DCOM' 'Complete' 'AppID RunAs values read.'
    } catch { Cover 'DCOM' 'Failed' $_.Exception.Message }
    if (@($svcs | Where-Object { $_.Name -eq 'COMSysApp' -and $_.State -eq 'Running' }).Count) {
        try {
            $col = (New-Object -ComObject COMAdmin.COMAdminCatalog -ErrorAction Stop).GetCollection('Applications'); $col.Populate()
            foreach ($a in $col) { Evidence ([string]$a.Value('Identity')) 'COM+ application' $a.Name $a.Name 'Configured' 'COM+ application identity.' 'COM+ catalog' }
            Cover 'COM+' 'Complete' 'COM+ catalog read.'
        } catch { Cover 'COM+' 'Failed' $_.Exception.Message }
    } else { Cover 'COM+' 'Not Checked' 'COM+ System Application is not running; reading the catalog could start it. Check identities in dcomcnfg if COM+ applications are used.' }
    try {
        $wl = Get-Item 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Winlogon' -ErrorAction Stop
        if ([string]$wl.GetValue('AutoAdminLogon') -eq '1' -and $wl.GetValue('DefaultUserName')) {
            $dd = [string]$wl.GetValue('DefaultDomainName'); $du = [string]$wl.GetValue('DefaultUserName')
            Evidence $(if ($dd -and $du -notmatch '\\') { "$dd\$du" } else { $du }) 'Automatic logon' 'Winlogon' 'Windows automatic logon' 'Enabled' 'Server logs on with this account at startup.' 'Winlogon registry'
        }
        Cover 'Automatic logon' 'Complete' 'Winlogon settings read.'
    } catch { Cover 'Automatic logon' 'Failed' $_.Exception.Message }
    try {
        # Filtered here because Get-SmbShare -Special $false raises an error when there are no such shares
        $shares = @(Get-SmbShare -ErrorAction Stop | Where-Object { -not $_.Special })
        foreach ($sh in $shares) {
            foreach ($ac in @(Get-SmbShareAccess -Name $sh.Name -ErrorAction Stop)) {
                if ((Resolve-Id $ac.AccountName).Scope -like 'Local*') { Evidence $ac.AccountName 'SMB share permission' $sh.Name 'File sharing' "$($ac.AccessControlType) $($ac.AccessRight)" "Path: $($sh.Path)" 'Get-SmbShareAccess' }
            }
        }
        Cover 'SMB shares' 'Complete' "$($shares.Count) share(s), not counting administrative shares. Share permissions only, not NTFS."
    } catch { Cover 'SMB shares' 'Failed' $_.Exception.Message }

    # --- Security log
    $logStatus = 'Complete'; $logNote = @()
    try {
        $oldest = (Get-WinEvent -LogName Security -Oldest -MaxEvents 1 -ErrorAction Stop).TimeCreated
        $from = (Get-Date).AddDays(-$Days)
        if ($oldest -gt $from) { $logStatus = 'Partial'; $logNote += "Log only goes back to $(Stamp $oldest), less than the $Days days requested." } else { $logNote += "Log covers the full $Days days." }
        $aud = ''; try { $aud = [string](auditpol.exe /get "/subcategory:{0CCE9215-69AE-11D9-BED3-505054503030}" /r 2>$null | Where-Object { $_ } | ConvertFrom-Csv | Select-Object -First 1).'Inclusion Setting' } catch { }
        if ($aud -match 'Success') { $logNote += "Logon auditing now: $aud." } else { $logStatus = 'Partial'; $logNote += "Successful logon auditing not confirmed (setting read: '$aud')." }
        $ms = [long]$Days * 86400000
        # Field positions are fixed by the event schema: name, domain, and the ones reported
        $defs = @(
            @{ Id=4624; Type='Logon activity';           User=5; Kind=8;  Src=18; Proc=17 }
            @{ Id=4625; Type='Failed logon activity';    User=5; Kind=10; Src=19; Proc=18 }
            @{ Id=4648; Type='Explicit credential use';  User=5; Kind=-1; Src=8;  Proc=11 }
        )
        $kinds = @{ '2'='Interactive'; '3'='Network'; '4'='Batch (task)'; '5'='Service'; '7'='Unlock'; '8'='Network cleartext'; '9'='New credentials'; '10'='RDP'; '11'='Cached interactive' }
        foreach ($d in $defs) {
            $xp = "*[System[(EventID=$($d.Id)) and TimeCreated[timediff(@SystemTime) <= $ms]] and EventData[Data[@Name='TargetDomainName']='$($me.ToUpper())' or Data[@Name='TargetDomainName']='$($me.ToLower())' or Data[@Name='TargetDomainName']='.']]"
            $ev = @()
            try { $ev = @(Get-WinEvent -LogName Security -FilterXPath $xp -MaxEvents $MaxEvents -ErrorAction Stop) }
            catch { if ($_.FullyQualifiedErrorId -notlike 'NoMatchingEventsFound*') { $logStatus = 'Partial'; $logNote += "Event $($d.Id) query failed: $($_.Exception.Message)" } }
            if ($ev.Count -ge $MaxEvents) { $logStatus = 'Partial'; $logNote += "Event $($d.Id): stopped at $MaxEvents events, oldest read $(Stamp $ev[-1].TimeCreated)." }
            $agg = @{}
            foreach ($e in $ev) {
                $n = [string]$e.Properties[$d.User].Value; if (-not $byName.ContainsKey($n)) { continue }
                $kind = ''; if ($d.Kind -ge 0) { $kind = [string]$e.Properties[$d.Kind].Value; if ($kinds[$kind]) { $kind = $kinds[$kind] } }
                $key = "$($n.ToLower())|$kind"
                if (-not $agg[$key]) { $agg[$key] = @{ Name=$n; Kind=$kind; Count=0; Last=$e.TimeCreated; Src=@{}; Proc=@{} } }
                $a = $agg[$key]; $a.Count++; if ($e.TimeCreated -gt $a.Last) { $a.Last = $e.TimeCreated }
                $s = [string]$e.Properties[$d.Src].Value; if ($s -and $s -ne '-') { $a.Src[$s] = 1 }
                $pr = [string]$e.Properties[$d.Proc].Value; if ($pr -and $pr -ne '-') { $a.Proc[$pr] = 1 }
            }
            foreach ($a in $agg.Values) {
                $srcLabel = $(if ($d.Id -eq 4648) { 'Target server' } else { 'Source' })
                $det = "Last: $(Stamp $a.Last)."
                if ($a.Src.Count)  { $det += " ${srcLabel}: " + ((@($a.Src.Keys | Sort-Object) | Select-Object -First 10) -join ', ') + $(if ($a.Src.Count -gt 10) { " and $($a.Src.Count - 10) more" }) + '.' }
                if ($a.Proc.Count) { $det += ' Process: ' + ((@($a.Proc.Keys | Sort-Object) | Select-Object -First 5) -join ', ') + $(if ($a.Proc.Count -gt 5) { " and $($a.Proc.Count - 5) more" }) + '.' }
                Evidence "$me\$($a.Name)" $d.Type $(if ($a.Kind) { $a.Kind } else { "Event $($d.Id)" }) 'Not identified by the event' "$($a.Count) event(s)" $det "Security log event $($d.Id)" 'Observed'
            }
        }
        Cover 'Security log' $logStatus ($logNote -join ' ')
    } catch { Cover 'Security log' 'Failed' $_.Exception.Message }

    # --- Configuration files: path and line numbers only
    if ($SkipConfigScan) { Cover 'Configuration files' 'Not Checked' 'Skipped with -SkipConfigScan.' }
    else {
        $ext = '.config','.xml','.ini','.json','.properties','.yml','.yaml','.conf','.cfg','.udl','.rdp','.bat','.cmd','.ps1','.vbs'
        $use = @(); $skipped = @()
        foreach ($r in @($roots | ForEach-Object { $_.TrimEnd('\') } | Sort-Object -Unique)) {
            if ($r -notmatch '^[A-Za-z]:\\.' -or $r -like "$env:windir*") { $skipped += $r; continue }
            if (-not (Test-Path -LiteralPath $r)) { $skipped += "$r (not found)"; continue }
            if (-not @($use | Where-Object { $r -like "$_\*" }).Count) { $use += $r }
        }
        # Built-in names such as Administrator are common words in files, so they need a computer prefix
        $rx = @{}; $pre = '(?:' + [regex]::Escape($me) + '|localhost|(?<![\w.])\.)\\{1,2}'
        foreach ($u in $raw) {
            $core = [regex]::Escape($u.Name) + '(?![\w-])'
            if ([int64]($u.SID -split '-')[-1] -lt 1000) { $core = $pre + $core } else { $core = '(?<![\w.-])' + $core }
            $rx[$u.Name] = New-Object regex($core, 'IgnoreCase')
        }
        $files = 0; $unread = 0; $big = 0; $max = 20000; $capped = $false; $dirErr = @()
        foreach ($r in $use) {
            if ($capped) { break }
            Get-ChildItem -LiteralPath $r -Recurse -File -Force -ErrorAction SilentlyContinue -ErrorVariable +dirErr | Where-Object { $ext -contains $_.Extension } | Select-Object -First ($max - $files) | ForEach-Object {
                $files++; $f = $_
                if ($f.Length -gt 5MB) { $big++; return }
                try { $txt = [IO.File]::ReadAllText($f.FullName) } catch { $unread++; return }
                foreach ($n in $rx.Keys) {
                    $m = $rx[$n].Matches($txt); if (-not $m.Count) { continue }
                    $lines = @($m | Select-Object -First 5 | ForEach-Object { ($txt.Substring(0, $_.Index) -split "`n").Count } | Sort-Object -Unique)
                    Evidence "$me\$n" 'Configuration file' $f.FullName "Folder: $r" "$($m.Count) mention(s)" "Line(s) $($lines -join ', '). Text not shown." 'File content search' 'Possible'
                }
            }
            if ($files -ge $max) { $capped = $true }
        }
        $note = "$files files in: $(if ($use) { $use -join '; ' } else { 'no folder' })."
        if ($skipped) { $note += " Not searched: $($skipped -join '; ')." }
        if ($unread -or $big -or $dirErr.Count) { $note += " Unreadable files: $unread. Over 5 MB: $big. Folder errors: $($dirErr.Count)." }
        if ($capped) { $note += " Stopped at $max files." }
        $note += ' Encrypted or database-stored settings cannot be seen.'
        Cover 'Configuration files' $(if ($capped -or $unread -or $big -or $dirErr.Count -or $skipped) { 'Partial' } else { 'Complete' }) $note
    }

    # --- What this script cannot settle
    if (@($svcs | Where-Object { $_.Name -match '^(MSSQLSERVER|MSSQL\$)' }).Count) { Cover 'SQL Server logins' 'Not Checked' "SQL Server is installed. The DBA should run: SELECT name, type_desc, is_disabled FROM sys.server_principals WHERE type IN ('U','G') AND name LIKE '$me\%'; and check SQL Agent proxies and credentials." }
    Cover 'NTFS permissions' 'Not Checked' 'Folder and file permissions granted directly to an account are not read.'
    Cover 'Use from other systems' 'Not Checked' 'Other servers, backup, monitoring, scanners or vaults may store this account. Logon sources above are the only hint.'
}

# ---------------------------------------------------------------- Collect
if (-not $OutputPath) { $OutputPath = Join-Path $(if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }) 'LocalAccount_Reports' }
if (-not (Test-Path -LiteralPath $OutputPath)) { New-Item -ItemType Directory -Path $OutputPath -Force | Out-Null }

$records = New-Object System.Collections.Generic.List[object]
$targets = @($ComputerName | Where-Object { $_ } | Select-Object -Unique); if (-not $targets) { $targets = @($env:COMPUTERNAME) }
foreach ($t in $targets) {
    Write-Host "Assessing $t ..." -ForegroundColor Cyan
    try {
        if ($t -in $env:COMPUTERNAME, 'localhost', '.') { $out = @(& $Collector $Days $MaxEvents $ConfigPath $SkipConfigScan.IsPresent) }
        else { $out = @(Invoke-Command -ComputerName $t -ScriptBlock $Collector -ArgumentList $Days, $MaxEvents, $ConfigPath, $SkipConfigScan.IsPresent -ErrorAction Stop) }
        foreach ($o in $out) { if ($o.Rec) { $records.Add($o) } }
    } catch {
        Write-Host "  FAILED: $($_.Exception.Message)" -ForegroundColor Red
        $records.Add([pscustomobject]@{ Rec='Coverage'; Server=$t; Check='Connection'; Status='Failed'; Detail="Server not fully assessed: $($_.Exception.Message)" })
    }
}

# ---------------------------------------------------------------- Assess
$servers  = @($records | Where-Object { $_.Rec -eq 'Server' })
$accounts = @($records | Where-Object { $_.Rec -eq 'Account' })
$evidence = @($records | Where-Object { $_.Rec -eq 'Evidence' })
$coverage = @($records | Where-Object { $_.Rec -eq 'Coverage' })

# ---------------------------------------------------------------- Fake names: A..Z, AA, AB ...
function Get-FakeName([int]$n) { $t = ''; do { $t = [string][char](65 + $n % 26) + $t; $n = [math]::Floor($n / 26) - 1 } while ($n -ge 0); $t }
# SERVER\name is the local account itself, so it must get the same fake name as that account
function Get-RunAsName($Srv) { $pre = "$($Srv.Server)\"; if ($Srv.RunAs -and $Srv.RunAs.StartsWith($pre, [StringComparison]::OrdinalIgnoreCase)) { $Srv.RunAs.Substring($pre.Length) } else { $Srv.RunAs } }
$fake = @{}; $i = 0
# Domain accounts and the person running the script are real names too, so they also get one
foreach ($n in @(@($accounts | ForEach-Object { $_.Account }) + @($evidence | ForEach-Object { $_.Account }) + @($servers | ForEach-Object { Get-RunAsName $_ }) | Where-Object { $_ })) {
    if (-not $fake.ContainsKey($n)) { $fake[$n] = Get-FakeName $i; $i++ }
}
$maskMap = @{}
foreach ($n in @($fake.Keys)) { $maskMap[$n] = $fake[$n] }
foreach ($n in @($fake.Keys | Sort-Object)) {
    # CORP\name and name@corp may also appear in text without the domain
    $short = $(if ($n -match '^[^\\]+\\(.+)$') { $Matches[1] } elseif ($n -match '^([^@]+)@') { $Matches[1] } else { '' })
    if ($short -and -not $maskMap.ContainsKey($short)) { $maskMap[$short] = $fake[$n] }
}
# Longest first. Names of 3+ characters are hidden even inside longer words (svc_app in svc_app_prod).
$maskPattern = @($maskMap.Keys | Sort-Object { $_.Length } -Descending | ForEach-Object {
    $e = [regex]::Escape($_)
    if ($_.Length -lt 3) { "(?<!\w)$e(?!\w)" } else { $e }
}) -join '|'
# Ordinary Windows words are left whole: "[A]istrators" would give away an account called Admin.
# A word that is itself an account name is not on this list and is still replaced.
$plainWords = @('Remote Desktop Users','Backup Operators','Administrators','Administrative','Administration','Administrator','Operators','Operator','Users','User','Guests','Guest','Backup','Services','Service','Server','System') | Where-Object { -not $maskMap.ContainsKey($_) }
if ($maskPattern) { $maskPattern = "(?<keep>(?<!\w)(?:$($plainWords -join '|'))(?!\w))|(?:$maskPattern)" }
function Hide-Names([string]$Text) {
    if (-not $maskPattern -or -not $Text) { return $Text }
    [regex]::Replace($Text, $maskPattern, [Text.RegularExpressions.MatchEvaluator]{ param($m) if ($m.Groups['keep'].Success) { $m.Value } else { '[' + $maskMap[$m.Value] + ']' } }, 'IgnoreCase')
}
function ConvertTo-Shared($Rows) {
    $textCols = 'Group Membership','Associated Application/Service','Evidence / Verification Method','Item','Application','State','Detail','RunAs'
    foreach ($row in @($Rows)) {
        $o = [ordered]@{}
        foreach ($c in $row.PSObject.Properties) {
            if ($c.Name -in 'Local Account','Account') { continue }   # Fake Name stays in its place
            if ($c.Name -eq 'Description') { $o[$c.Name] = $(if ($c.Value) { '[hidden in shared copy]' } else { '' }) }
            elseif ($c.Name -in $textCols) { $o[$c.Name] = Hide-Names $c.Value }
            else { $o[$c.Name] = $c.Value }
        }
        [pscustomobject]$o
    }
}
$Pending  = "To be confirmed - $OwnerContact"

$risk = @{
    'Windows service'         = 'Service will not start at next restart, or loses access.'
    'Scheduled task'          = 'Task will stop running.'
    'IIS application pool'    = 'Application pool stops; its sites return errors (HTTP 503).'
    'IIS virtual directory'   = 'Site cannot read its content folder.'
    'IIS anonymous identity'  = 'Anonymous visitors are refused.'
    'DCOM application'        = 'Component cannot start.'
    'COM+ application'        = 'Component cannot start.'
    'Automatic logon'         = 'Server does not log on by itself after a restart; anything that needs that session stops.'
    'SMB share permission'    = 'Users or systems connecting with this account lose access to the share.'
    'Running process'         = 'The program loses its identity; the effect depends on what started it.'
    'Logon activity'          = 'Whatever is logging on with this account will fail.'
    'Failed logon activity'   = 'Something still tries this account with a wrong or old credential, or it is being probed.'
    'Explicit credential use' = 'A program or user on this server supplies these credentials and will fail.'
    'Configuration file'      = 'If the setting is live, the application will fail to authenticate.'
    'Task arguments'          = 'If the argument is a logon name, the task will fail.'
}

$assessment = New-Object System.Collections.Generic.List[object]
$summary    = New-Object System.Collections.Generic.List[object]
function Add-Row($Server, $Account, $Status, $Groups, $Admin, $E, $RiskText, $Action) {
    $assessment.Add([pscustomobject][ordered]@{
        'Server Name' = $Server; 'Local Account' = $Account; 'Fake Name' = $fake[$Account]; 'Account Status' = $Status; 'Group Membership' = $Groups; 'Administrator' = $Admin
        'Associated Application/Service' = $E.App; 'Dependency Type' = $E.Type; 'Evidence Strength' = $E.Strength; 'Evidence / Verification Method' = $E.Text
        'Application or Service Owner' = $Pending; 'Risk / Impact' = $RiskText; 'Recommended Action' = $Action; 'Owner Confirmation' = 'Pending' })
}
foreach ($a in $accounts) {
    $ev   = @($evidence | Where-Object { $_.Server -eq $a.Server -and $_.Scope -eq 'Local' -and $_.Account -eq $a.Account })
    $gaps = @($coverage | Where-Object { $_.Server -eq $a.Server -and $_.Status -in 'Partial','Failed','Not Checked' } | ForEach-Object { $_.Check })
    $ver  = @($ev | Where-Object { $_.Strength -eq 'Verified' }); $obs = @($ev | Where-Object { $_.Strength -eq 'Observed' }); $pos = @($ev | Where-Object { $_.Strength -eq 'Possible' })
    $coreFailed = @($coverage | Where-Object { $_.Server -eq $a.Server -and $_.Status -eq 'Failed' } | ForEach-Object { $_.Check })
    $rid  = [int64]($a.Sid -split '-')[-1]
    $status = $(if ($a.Enabled) { 'Enabled' } else { 'Disabled' }) + $(if ($a.Locked) { ', locked out' })

    if ($ver.Count) {
        $result = $(if ($a.Enabled) { 'REQUIRED - do not change' } else { 'DISABLED BUT STILL CONFIGURED' })
        $action = $(if ($a.Enabled) { 'Keep. Owner to confirm the dependency and agree a replacement before any change.' } else { 'Owner to confirm whether the item is retired or already failing.' })
    }
    elseif ($obs.Count) { $result = 'ACTIVITY SEEN - dependency not identified'; $action = 'Keep. Owner to explain who or what uses the account.' }
    elseif ($pos.Count) { $result = 'POSSIBLE DEPENDENCY'; $action = 'Keep. Owner to check the listed item.' }
    elseif ($coreFailed.Count) { $result = 'INCOMPLETE - a core check failed'; $action = "No conclusion possible. Fix and repeat: $($coreFailed -join ', ')." }
    elseif ($rid -lt 1000) { $result = 'BUILT-IN ACCOUNT - no dependency found'; $action = 'Windows built-in: cannot be deleted. Handle under the server security baseline.' }
    else { $result = 'NO DEPENDENCY FOUND - NOT CONFIRMED UNUSED'; $action = 'Keep until the owner confirms in writing and the open checks are closed. Then consider for remediation.' }

    $summary.Add([pscustomobject][ordered]@{ 'Server Name'=$a.Server; 'Local Account'=$a.Account; 'Fake Name'=$fake[$a.Account]; 'Account Status'=$status; 'Administrator'=$a.IsAdmin; 'Result'=$result
        'Verified'=$ver.Count; 'Observed'=$obs.Count; 'Possible'=$pos.Count; 'Last Logon'=$(if ($a.LastLogon) { $a.LastLogon } else { 'None recorded' }); 'Password Last Set'=$(if ($a.PasswordLastSet) { $a.PasswordLastSet } else { 'None recorded' }); 'Description'=$a.Description; 'Open Checks'=($gaps -join '; ') })

    if ($ev.Count) {
        foreach ($e in @($ver + $obs + $pos)) {
            Add-Row $a.Server $a.Account $status $a.Groups $a.IsAdmin @{ App=$(if ($e.Application) { "$($e.Item) - $($e.Application)" } else { $e.Item }); Type=$e.Type; Strength=$e.Strength; Text="$($e.Source). $($e.State). $($e.Detail)" } $risk[$e.Type] $action
        }
    } else {
        Add-Row $a.Server $a.Account $status $a.Groups $a.IsAdmin @{ App='None found'; Type='None found'; Strength='Unverified'; Text="No match in the sources read. Open checks: $(if ($gaps) { $gaps -join ', ' } else { 'owner confirmation' })." } 'Unknown. No evidence found is not proof that the account is unused.' $action
    }
}
foreach ($e in @($evidence | Where-Object { $_.Scope -eq 'LocalMissing' })) {
    Add-Row $e.Server $e.Account 'Not found on server' 'Not applicable' 'Not applicable' @{ App="$($e.Item) - $($e.Application)"; Type=$e.Type; Strength=$e.Strength; Text="$($e.Source). $($e.State). $($e.Detail)" } 'Refers to a local account that does not exist. The item probably already fails.' 'Owner to confirm whether the item is still needed.'
}

# ---------------------------------------------------------------- Report
$base = Join-Path $OutputPath ("LocalAccountDependency_{0}" -f (Get-Date -Format 'yyyyMMdd_HHmmss'))
function ConvertTo-Table($Rows) {
    $Rows = @($Rows); if (-not $Rows.Count) { return '<p>No rows.</p>' }
    $cols = @($Rows[0].PSObject.Properties.Name)
    $sb = New-Object Text.StringBuilder
    [void]$sb.Append('<div class="w"><table><tr>'); foreach ($c in $cols) { [void]$sb.Append('<th>' + [Net.WebUtility]::HtmlEncode($c) + '</th>') }; [void]$sb.Append('</tr>')
    foreach ($r in $Rows) {
        [void]$sb.Append('<tr>')
        foreach ($c in $cols) {
            $v = [string]$r.$c; $cls = ''
            if ($c -in 'Status','Result','Evidence Strength') { if ($v -match '^(REQUIRED|DISABLED BUT|Failed|Verified)') { $cls = ' class="r"' } elseif ($v -match '^(ACTIVITY|POSSIBLE|INCOMPLETE|NO DEP|Partial|Not Checked|Observed|Possible|Unverified)') { $cls = ' class="a"' } }
            [void]$sb.Append("<td$cls>" + [Net.WebUtility]::HtmlEncode($v) + '</td>')
        }
        [void]$sb.Append('</tr>')
    }
    [void]$sb.Append('</table></div>'); $sb.ToString()
}
$failed = @($coverage | Where-Object { $_.Status -eq 'Failed' }).Count
function Write-Report($Base, $Note, $Srv, $Sum, $Asm, $Evi, $Cov) {
@($Asm) | Export-Csv "$($Base)_Assessment.csv" -NoTypeInformation -Encoding UTF8
@($Evi) | Export-Csv "$($Base)_Evidence.csv" -NoTypeInformation -Encoding UTF8
@($Cov) | Export-Csv "$($Base)_Coverage.csv" -NoTypeInformation -Encoding UTF8
$html = @"
<!DOCTYPE html><html lang="en"><head><meta charset="utf-8"><title>Local Account Dependency Assessment</title><style>
body{font:14px/1.45 "Segoe UI",Arial,sans-serif;color:#1c2733;margin:24px}h1{font-size:22px;margin:0 0 4px}h2{font-size:17px;margin:28px 0 8px}
.w{overflow-x:auto}table{border-collapse:collapse;width:100%}th,td{border:1px solid #cfd6de;padding:6px 8px;text-align:left;vertical-align:top;overflow-wrap:break-word;max-width:340px}
th{background:#1f3a56;color:#fff}.r{background:#fbe3e1}.a{background:#fdf1d3}.n{border:1px solid #c98a00;background:#fdf1d3;padding:10px 12px}
@media print{@page{size:A3 landscape}body{margin:0;font-size:11px}.w{overflow:visible}td{overflow-wrap:anywhere}}</style></head><body>
<h1>Local Account Dependency Assessment</h1><p>Generated $(Get-Date -Format 'yyyy-MM-dd HH:mm'), script build $ScriptBuild. Read-only.</p>
<p><b>$Note</b></p>
<p class="n"><b>Not a final confirmation.</b> No account is approved for change. Ownership and dependencies must be confirmed by $([Net.WebUtility]::HtmlEncode($OwnerContact)). Failed checks: $failed.</p>
<h2>Servers</h2>$(ConvertTo-Table $Srv)
<h2>Result per account</h2>$(ConvertTo-Table $Sum)
<h2>Assessment</h2><p>Verified: configured identity. Observed: seen active. Possible: name match that a person must confirm.</p>$(ConvertTo-Table $Asm)
<h2>What was and was not checked</h2>$(ConvertTo-Table $Cov)
</body></html>
"@
[IO.File]::WriteAllText("$Base.html", $html, (New-Object Text.UTF8Encoding($false)))
}
$srvRows = @($servers | Select-Object Server,OS,Domain,LastBoot,Collected,RunAs)
$eviRows = @($evidence | Select-Object Server,Scope,Account,@{n='Fake Name';e={ $fake[$_.Account] }},Type,Item,Application,State,Strength,Detail,Source)
$covRows = @($coverage | Select-Object Server,Check,Status,Detail)
Write-Report $base 'CONFIDENTIAL: contains real account names and the key to the fake names. Do not share.' $srvRows $summary.ToArray() $assessment.ToArray() $eviRows $covRows
Write-Report "$($base)_SHARE" 'Shared copy: account names are replaced with fake names.' @(ConvertTo-Shared $srvRows) @(ConvertTo-Shared $summary.ToArray()) @(ConvertTo-Shared $assessment.ToArray()) @(ConvertTo-Shared $eviRows) @(ConvertTo-Shared $covRows)

$summary | Format-Table 'Server Name','Local Account','Fake Name','Account Status','Administrator','Result' -AutoSize | Out-String -Width 200 | Write-Host
foreach ($c in @($coverage | Where-Object { $_.Status -in 'Failed','Partial' })) { Write-Host ("{0} {1}: {2} - {3}" -f $c.Status.ToUpper(), $c.Server, $c.Check, $c.Detail) -ForegroundColor Yellow }
Write-Host "CONFIDENTIAL (real names + key): $base.html" -ForegroundColor Red
Write-Host "TO SHARE (fake names only):      $($base)_SHARE.html" -ForegroundColor Green
Write-Host 'Each set also has _Assessment.csv, _Evidence.csv and _Coverage.csv.' -ForegroundColor Green
