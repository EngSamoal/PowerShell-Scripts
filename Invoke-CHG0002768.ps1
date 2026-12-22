# CHG0002768 - Qualys VA + Policy Compliance remediation (Windows Server 2025, GCP)
# Run ON EACH SERVER, in Windows PowerShell 5.1 opened as Administrator. No PowerCLI needed.
#   . C:\temp\Invoke-CHG0002768.ps1    loads the commands, changes nothing
#   Test-CR      read-only: checks every finding of the two reports on this server, saves a CSV
#   Set-CR       fixes the compliance settings (Tier A + B), saves the old values first
#   Update-CR    updates the software (Google agents, Cloud SDK, Azure Arc, PowerShell 7, Edge, VC++, .NET 8)
#   Undo-CR      puts the old compliance settings back (software updates are undone with the GCP snapshot)
# Tier A = no impact expected. Tier B = small impact possible, validate on the first server.
# Tier C = never changed by this script (needs a decision; it can lock users out or cannot be undone).
# Tier F = firewall policy, set only when that firewall profile is already ON (so nothing changes in traffic).
$CR = 'C:\temp\CHG0002768'
New-Item -ItemType Directory $CR -Force | Out-Null
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

$SpecText = @'
1071|ACC|B|SEC|MinimumPasswordLength|||14|ge:14|8|'Minimum Password Length' setting
1318|ACC|B|SEC|PasswordHistorySize|||24|ge:24|5|'Enforce password history' setting
19057|ACC|A|REG|CCS\Control\SAM|RelaxMinimumPasswordLengthLimits|DWord|1|eq:1|Key Not Found|'Relax minimum password length limits' setting
8366|ACC|A|NAME|501||||renamed|Account not Renamed|name of the 'Built-in Guest' account (also QID 105228)
8367|ACC|C|NAME|500||||renamed|Account not Renamed|name of the 'Built-in Administrator' account
2181|URA|B|URA|SeNetworkLogonRight|||S-1-5-32-544,S-1-5-11|only|BUILTIN\Administrators, BUILTIN\Backup Operators, BUILTIN\Users, Ev...|Right: 'Access this computer from the network' right
2186|URA|B|URA|SeBackupPrivilege|||S-1-5-32-544|only|BUILTIN\Administrators, BUILTIN\Backup Operators|Right: 'Back up files and directories' right
2391|URA|B|URA|SeInteractiveLogonRight|||S-1-5-32-544,S-1-5-32-551|only|BUILTIN\Administrators, BUILTIN\Backup Operators, BUILTIN\Users|Right: 'Allow log on locally (SeInteractiveLogonRight)' right
2399|URA|B|URA|SeRestorePrivilege|||S-1-5-32-544|only|BUILTIN\Administrators, BUILTIN\Backup Operators|Right: 'Restore files and directories (SeRestorePrivilege)' right
2400|URA|B|URA|SeShutdownPrivilege|||S-1-5-32-544|only|BUILTIN\Administrators, BUILTIN\Backup Operators|Right: 'Shut down the system (SeShutdownPrivilege)' right
2197|URA|A|DENY|SeDenyBatchLogonRight|||S-1-5-32-546|has|Right not assigned|Right: 'Deny logon as a batch job' right
2198|URA|A|DENY|SeDenyServiceLogonRight|||S-1-5-32-546|has|Right not assigned|Right: 'Deny logon as a service' right
2199|URA|A|DENY|SeDenyInteractiveLogonRight|||S-1-5-32-546|has|Right not assigned|Right: 'Deny log on locally' right
2196|URA|C|DENY|SeDenyNetworkLogonRight|||S-1-5-32-546,S-1-5-114|has|Right not assigned|Right: 'Deny Access to this computer from the network' right
2200|URA|C|DENY|SeDenyRemoteInteractiveLogonRight|||S-1-5-32-546,S-1-5-113|has|Right not assigned|Right: 'Deny logon through terminal (Remote Desktop) service' right
2608|AUD|A|REG|CCS\Control\Lsa|SCENoApplyLegacyAuditPolicy|DWord|1|eq:1|Key not found|'Audit: Force audit policy subcategory settings (Windows Vista or later)...
4473|AUD|A|AUD|{0CCE9213-69AE-11D9-BED3-505054503030}|IPsec Driver||3|in:3|No Auditing (0)|audit setting 'IPsec Driver' (advanced audit setting)
4482|AUD|A|AUD|{0CCE921C-69AE-11D9-BED3-505054503030}|Other Logon/Logoff Events||3|in:3|No Auditing (0)|audit setting 'Other Logon/Logoff Events' (advanced audit setting)
4490|AUD|A|AUD|{0CCE9224-69AE-11D9-BED3-505054503030}|File Share||3|in:3|No Auditing (0)|audit setting 'File Share' (advanced audit setting)
4494|AUD|A|AUD|{0CCE9228-69AE-11D9-BED3-505054503030}|Sensitive Privilege Use||1|in:1,3|No Auditing (0)|audit setting 'Sensitive Privilege Use' (advanced audit setting)
4497|AUD|A|AUD|{0CCE922B-69AE-11D9-BED3-505054503030}|Process Creation||1|in:1,3|No Auditing (0)|audit setting 'Process Creation' (advanced audit setting)
4503|AUD|A|AUD|{0CCE9231-69AE-11D9-BED3-505054503030}|Authorization Policy Change||1|in:1,3|No Auditing (0)|audit setting 'Authorization Policy Change' (advanced audit setting)
4506|AUD|A|AUD|{0CCE9234-69AE-11D9-BED3-505054503030}|Other Policy Change Events||2|in:2,3|No Auditing (0)|audit setting 'Other Policy Change Events' (advanced audit setting)
4511|AUD|A|AUD|{0CCE9239-69AE-11D9-BED3-505054503030}|Application Group Management||3|in:3|No Auditing (0)|audit setting 'Application Group Management' (advanced audit setting)
4517|AUD|A|AUD|{0CCE923F-69AE-11D9-BED3-505054503030}|Credential Validation||3|in:3|Success (1)|audit setting 'Credential Validation' (advanced audit setting)
4520|AUD|A|AUD|{0CCE9244-69AE-11D9-BED3-505054503030}|Detailed File Share||2|in:2,3|No Auditing (0)|audit setting 'Detailed File Share' (advanced audit setting)
8255|AUD|A|AUD|{0CCE9245-69AE-11D9-BED3-505054503030}|Removable Storage||3|in:3|No Auditing (0)|audit setting 'Removable Storage' (advanced audit setting)
10152|AUD|A|AUD|{0CCE9249-69AE-11D9-BED3-505054503030}|Group Membership||1|in:1,3|No Auditing (0)|audit setting 'Audit Group Membership' (advanced audit setting)
7502|AUD|A|REG|P\Windows\EventLog\Application|MaxSize|DWord|32768|ge:32768|Key not found|'Application: Maximum log size' setting (in KB)
7503|AUD|A|REG|P\Windows\EventLog\Security|MaxSize|DWord|196608|ge:196608|Key not found|'Security: Maximum log size' setting (in KB)
7504|AUD|A|REG|P\Windows\EventLog\System|MaxSize|DWord|32768|ge:32768|Key not found|'System: Maximum log size' setting (in KB)
9014|AUD|A|REG|P\Windows\EventLog\Setup|MaxSize|DWord|32768|ge:32768|Key not found|'Setup: Maximum Log Size (KB)' setting
1463|AUD|A|REG|CCS\Services\Eventlog\Security|WarningLevel|DWord|90|le:90|Key not found|'MSS: (WarningLevel) Percentage threshold for the security event log at ...
9440|AUD|A|REG|CV\System\Audit|ProcessCreationIncludeCmdLine_Enabled|DWord|1|eq:1|Not Configured|'Include command line in process creation events' setting
8233|AUD|A|REG|CCS\Control\Lsa\MSV1_0|AuditReceivingNTLMTraffic|DWord|2|eq:2|Key not found|Status 'Network Security:Restrict NTLM: Audit Incoming NTLM Traffic' set...
8243|AUD|A|REG|CCS\Control\Lsa\MSV1_0|RestrictSendingNTLMTraffic|DWord|1|in:1,2|Key not found|'Network Security:Restrict NTLM: Outgoing NTLM traffic to remote servers'
1149|NET|B|REG|CCS\Services\LanmanWorkstation\Parameters|RequireSecuritySignature|DWord|1|eq:1|Key not found|'Microsoft network client: Digitally sign communications (always)' setting
1189|NET|B|REG|CCS\Services\LanManServer\Parameters|RequireSecuritySignature|DWord|1|eq:1|Key not found|'Microsoft network server: Digitally sign communication (always)' settin...
1153|NET|A|REG|CCS\Control\Lsa|RestrictAnonymous|DWord|1|eq:1|None. Rely on default permissions. (0)|'Network Access: Do not allow Anonymous Enumeration of SAM Accounts and ... (also QID 90044)
1172|NET|A|REG|CCS\Services\Tcpip\Parameters|DisableIPSourceRouting|DWord|2|eq:2|Key not found|'MSS: (DisableIPSourceRouting) IP source routing protection level (prote...
4741|NET|A|REG|CCS\Services\Tcpip6\Parameters|DisableIPSourceRouting|DWord|2|eq:2|Key not found|'MSS: (DisableIPSourceRoutingIPv6) IP source routing protection level (p...
1193|NET|A|REG|CCS\Services\Tcpip\Parameters|EnableICMPRedirect|DWord|0|eq:0|Key not found|'MSS: Allow ICMP redirects to override OSPF generated routes (EnableICMP...
1195|NET|A|REG|CCS\Services\NetBT\Parameters|NoNameReleaseOnDemand|DWord|1|eq:1|Key not found|'MSS: (NoNameReleaseOnDemand) Allow the computer to ignore NetBIOS name ...
11195|NET|A|REG|CCS\Services\NetBT\Parameters|NodeType|DWord|2|eq:2|Not Configured|'NetBIOS node type' setting
1387|NET|B|REG|CCS\Control\Lsa|LmCompatibilityLevel|DWord|5|eq:5|Key not found|'Network Security: LAN Manager Authentication Level' setting
1389|NET|B|REG|CCS\Control\Lsa\MSV1_0|NTLMMinClientSec|DWord|537395200|eq:537395200|Require 128-bit encryption (536870912)|'Network Security: Minimum session security for NTLM SSP based (includin...
1390|NET|B|REG|CCS\Control\Lsa\MSV1_0|NTLMMinServerSec|DWord|537395200|eq:537395200|Require 128-bit encryption (536870912)|'Network Security: Minimum session security for NTLM SSP based (includin...
1513|NET|A|REG|P\Windows NT\Rpc|EnableAuthEpResolution|DWord|1|eq:1|Key not found|'RPC Endpoint Mapper Client Authentication' setting
5264|NET|A|REG|CCS\Services\LanManServer\Parameters|SMBServerNameHardeningLevel|DWord|1|in:1,2|Key not found|'Microsoft network server: Server SPN target name validation level' setting
5265|NET|A|REG|CCS\Control\Lsa\MSV1_0|AllowNullSessionFallback|DWord|0|eq:0|Key not found|'Network security: Allow LocalSystem NULL session fallback' setting
5266|NET|A|REG|CCS\Control\Lsa|UseMachineID|DWord|1|eq:1|Key not found|'Network security: Allow Local System to use computer identity for NTLM'...
5267|NET|A|REG|CCS\Control\Lsa\pku2u|AllowOnlineID|DWord|0|eq:0|Key not found|'Network security: Allow PKU2U authentication requests to this computer ...
8231|NET|C|REG|CV\System\Kerberos\Parameters|SupportedEncryptionTypes|DWord|2147483640|eq:2147483640|Key not found|'Network Security:Configure encryption types allowed for Kerberos'
8248|NET|A|REG|P\Windows\WinRM\Client|AllowDigest|DWord|0|eq:0|Key not found|'Disallow Digest authentication' setting (WinRM client)
8251|NET|A|REG|P\Windows\WinRM\Service|DisableRunAs|DWord|1|eq:1|Key not found|'Disallow WinRM from storing RunAs credentials' setting (WinRM service)
10592|NET|A|REG|P\Windows\NetworkProvider\HardenedPaths|\\*\NETLOGON|String|RequireMutualAuthentication=1, RequireIntegrity=1, RequirePrivacy=1|unc|Not Configured|'Hardened UNC Paths' setting for Netlogon
10593|NET|A|REG|P\Windows\NetworkProvider\HardenedPaths|\\*\SYSVOL|String|RequireMutualAuthentication=1, RequireIntegrity=1, RequirePrivacy=1|unc|Not Configured|'Hardened UNC Paths' setting for Sysvol
10968|NET|B|REG|CCS\Control\Lsa|RestrictRemoteSAM|String|O:BAG:BAD:(A;;RC;;;BA)|eq:O:BAG:BAD:(A;;RC;;;BA)|Not Configured|Network access: Restrict clients allowed to make remote calls to SAM
11192|NET|A|REG|P\Windows NT\DNSClient|EnableMulticast|DWord|0|eq:0|Not Configured|'Turn off multicast name resolution' setting
25358|NET|B|REG|P\Windows NT\DNSClient|EnableNetbios|DWord|2|in:0,2|Not Configured or Disabled|Windows - Status of NetBIOS name resolution
11281|NET|A|REG|CCS\Services\LanManServer\Parameters|SMB1|DWord|0|eq:0|Key not found|'SMB v1' protocol for LanManServer services on Windows
12013|NET|A|REG|P\Windows\CredentialsDelegation|AllowProtectedCreds|DWord|1|eq:1|Not Configured|'Remote host allows delegation of non-exportable credentials' (AllowProt...
14415|NET|A|REG|CV\System\CredSSP\Parameters|AllowEncryptionOracle|DWord|0|eq:0|Key not found|'Encryption Oracle Remediation' group policy
22064|NET|A|REG|HKLM\SOFTWARE\Microsoft\Windows\CurrentVersion\Internet Settings\WinHttp|DisableWpad|DWord|1|eq:1|Setting not found|Web proxy Auto Discovery (DisableWpad)
31693|NET|B|REG|HKLM\SOFTWARE\Microsoft\Windows\CurrentVersion\Internet Settings|DisableProxyAuthenticationSchemes|DWord|256|in:256,287|Disabled / Key not found|'Disable authentication over loopback interfaces' setting
29570|NET|A|REG|P\Windows\LanmanServer|AuditClientDoesNotSupportEncryption|DWord|1|eq:1|Setting not found|'Network\Lanman: Server Audit client does not support encryption' settin...
29571|NET|A|REG|P\Windows\LanmanServer|AuditClientDoesNotSupportSigning|DWord|1|eq:1|Setting not found|'Network\Lanman Server: Audit client does not support signing' setting o...
29572|NET|A|REG|P\Windows\LanmanServer|AuditInsecureGuestLogon|DWord|1|eq:1|Setting not found|'Network\Lanman Server: Audit insecure guest logon' setting on the host
29573|NET|A|REG|P\Windows\LanmanServer|EnableAuthRateLimiter|DWord|1|eq:1|Setting not found|'Network\Lanman Server:Enable authentication rate limiter' setting on th...
29577|NET|A|REG|P\Windows\LanmanServer|InvalidAuthenticationDelayTimeInMs|DWord|2000|ge:2000|Setting not found|'Network\Lanman Server: Set authentication rate limiter delay (milliseco...
29576|NET|B|REG|P\Windows\LanmanServer|MinSmb2Dialect|DWord|785|eq:785|Setting not found|'Network\Lanman Server: Mandate the minimum version of SMB' setting on t...
29574|NET|A|REG|P\Windows\Bowser|EnableMailslots|DWord|0|eq:0|Setting not found|'Network\Lanman Server: Enable remote mailslots' setting on the host
29581|NET|A|REG|P\Windows\NetworkProvider|EnableMailslots|DWord|0|eq:0|Setting not found|'Enable remote mailslots (LanmanWorkstation)' settong on the host
29578|NET|A|REG|P\Windows\LanmanWorkstation|AuditInsecureGuestLogon|DWord|1|eq:1|Setting not found|'Network\Lanman Workstation: Audit insecure guest logon (LanmanWorkstati...
29579|NET|A|REG|P\Windows\LanmanWorkstation|AuditServerDoesNotSupportEncryption|DWord|1|eq:1|Setting not found|'Audit server does not support encryption (LanmanWorkstation)' setting o...
29580|NET|A|REG|P\Windows\LanmanWorkstation|AuditServerDoesNotSupportSigning|DWord|1|eq:1|Setting not found|'Audit server does not support signing (LanmanWorkstation)' setting on t...
29583|NET|B|REG|P\Windows\LanmanWorkstation|MinSmb2Dialect|DWord|785|eq:785|Setting not found|'Mandate the minimum version of SMB (LanmanWorkstation)' setting on the ...
29584|NET|B|REG|P\Windows\LanmanWorkstation|RequireEncryption|DWord|1|eq:1|Setting not found|'Require Encryption (LanmanWorkstation)' setting on the host
QID90007|NET|B|REG|HKLM\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Winlogon|CachedLogonsCount|String|0|eq:0|10|QID 90007 Enabled Cached Logon Credential
2635|RDP|A|REG|TS|MinEncryptionLevel|DWord|3|eq:3|Key not found|'Set Client Connection Encryption Level' setting (Terminal Services)
3875|RDP|B|REG|TS|fDisableCdm|DWord|1|eq:1|Key not found|'Do not allow drive redirection' setting (Terminal Services)
3876|RDP|A|REG|TS|DisablePasswordSaving|DWord|1|eq:1|Key not found|'Do not allow passwords to be saved' setting (Terminal Services)
3891|RDP|C|REG|TS|fPromptForPassword|DWord|1|eq:1|Key not found|'Always prompt for password upon connection' setting (Terminal Services)
3899|RDP|A|REG|TS|fAllowToGetHelp|DWord|0|eq:0|Key not found|'Solicited Remote Assistance' policy setting (Terminal Services)
4133|RDP|A|REG|TS|fEncryptRPCTraffic|DWord|1|eq:1|Key not found|'Require secure RPC communication' setting
4137|RDP|B|REG|TS|MaxIdleTime|DWord|900000|range:1-900000|RegTopKey not found|'Set time limit for active but idle Terminal Services sessions (and Idle...
4139|RDP|A|REG|TS|PerSessionTempDir|DWord|1|eq:1|Not Configured|'Do not use temporary folders per session' Group Policy setting
4140|RDP|A|REG|TS|DeleteTempDirsOnExit|DWord|1|eq:1|Not Configured|'Do not delete temp folder upon exit' setting
10404|RDP|A|REG|TS|UserAuthentication|DWord|1|eq:1|Not Configured|'Require user authentication for remote connections by using Network Lev...
10431|RDP|A|REG|TS|SecurityLayer|DWord|2|eq:2|Not Configured|'Require use of specific security layer for remote (RDP) connections' se...
1524|FW|A|REG|FWP\DomainProfile\Logging|LogDroppedPackets|DWord|1|eq:1|Key not found|'Windows Firewall: Log dropped packets (Domain)' setting
1525|FW|A|REG|FWP\DomainProfile\Logging|LogFilePath|String|%SystemRoot%\System32\logfiles\firewall\domainfw.log|any|Key not found|'Windows Firewall: Log file path and name (Domain)' setting
1526|FW|A|REG|FWP\DomainProfile\Logging|LogFileSize|DWord|16384|ge:16384|Key not found|'Windows Firewall: Log File Size (Domain)' setting
1527|FW|A|REG|FWP\DomainProfile\Logging|LogSuccessfulConnections|DWord|1|eq:1|Key not found|'Windows Firewall: Log Successful Connections (Domain)' setting
8160|FW|A|REG|FWP\PrivateProfile\Logging|LogFileSize|DWord|16384|ge:16384|Key not found|'Windows Firewall: Log File Size (Private)' setting
8161|FW|A|REG|FWP\PrivateProfile\Logging|LogFilePath|String|%SystemRoot%\System32\logfiles\firewall\privatefw.log|any|Key not found|'Windows Firewall: Log file path and name (Private)' setting
8162|FW|A|REG|FWP\PrivateProfile\Logging|LogSuccessfulConnections|DWord|1|eq:1|Key not found|'Windows Firewall: Log Successful Connections (Private)' setting
8163|FW|A|REG|FWP\PrivateProfile\Logging|LogDroppedPackets|DWord|1|eq:1|Key not found|'Windows Firewall: Log dropped packets (Private)' setting
8165|FW|A|REG|FWP\PublicProfile\Logging|LogDroppedPackets|DWord|1|eq:1|Key not found|'Windows Firewall: Log dropped packets (Public)' setting
8166|FW|A|REG|FWP\PublicProfile\Logging|LogFilePath|String|%SystemRoot%\System32\logfiles\firewall\publicfw.log|any|Key not found|'Windows Firewall: Log file path and name (Public)' setting
8167|FW|A|REG|FWP\PublicProfile\Logging|LogSuccessfulConnections|DWord|1|eq:1|Key not found|'Windows Firewall: Log Successful Connections (Public)' setting
8168|FW|A|REG|FWP\PublicProfile\Logging|LogFileSize|DWord|16384|ge:16384|Key not found|'Windows Firewall: Log File Size (Public)' setting
3962|FW|A|REG|FWP\DomainProfile|DisableNotifications|DWord|1|eq:1|Key not found|'Windows Firewall: Display a notification (Domain)' setting
3964|FW|A|REG|FWP\PrivateProfile|DisableNotifications|DWord|1|eq:1|Key not found|'Windows Firewall: Display a notification (Private)' setting
3965|FW|A|REG|FWP\PublicProfile|DisableNotifications|DWord|1|eq:1|Key not found|'Windows Firewall: Display a notification (Public)' setting
3952|FW|F|REG|FWP\DomainProfile|EnableFirewall|DWord|1|eq:1|Key not found|'Windows Firewall: Firewall state (Domain)' setting
3951|FW|F|REG|FWP\PrivateProfile|EnableFirewall|DWord|1|eq:1|Key not found|'Windows Firewall: Firewall state (Private)' setting
3950|FW|F|REG|FWP\PublicProfile|EnableFirewall|DWord|1|eq:1|Key not  found|'Windows Firewall: Firewall state (Public)' setting
3949|FW|F|REG|FWP\DomainProfile|DefaultInboundAction|DWord|1|eq:1|Key not found|'Windows Firewall: Inbound connections (Domain)' setting
3948|FW|F|REG|FWP\PrivateProfile|DefaultInboundAction|DWord|1|eq:1|Key not found|'Windows Firewall: Inbound connections (Private)' setting
3932|FW|F|REG|FWP\PublicProfile|DefaultInboundAction|DWord|1|eq:1|Key not found|'Windows Firewall: Inbound connections (Public)' setting
3960|FW|C|REG|FWP\PublicProfile|AllowLocalPolicyMerge|DWord|0|eq:0|Key not found|'Windows Firewall: Apply local firewall rules (Public)' setting
3966|FW|C|REG|FWP\PublicProfile|AllowLocalIPsecPolicyMerge|DWord|0|eq:0|Not configured|'Windows Firewall: Apply local connection security rules (Public)' setting
1134|UAC|B|REG|CV\System|LegalNoticeCaption|String|Authorized Use Only|any|(empty)|'logon banner title' setting (Legal Notice)
3778|UAC|B|REG|CV\System|LegalNoticeText|String|This system is for authorized users only. All activity may be monitored and recorded.|any|(empty)|contents of the 'login banner' (Windows/Unix/Linux)
1190|UAC|A|REG|CV\System|DontDisplayLastUserName|DWord|1|eq:1|Disabled (0)|'Interactive Logon: Do Not Display Last User Name' setting
1377|UAC|B|REG|HKLM\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Winlogon|ForceUnlockLogon|DWord|1|eq:1|Disabled (0)|'Interactive Logon: Require Domain Controller authentication to unlock w...
1378|UAC|A|REG|HKLM\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Winlogon|ScRemoveOption|String|1|in:1,2,3|No action (0)|'Interactive Logon: Smart Card Removal Behavior' setting
2586|UAC|B|REG|CV\System|FilterAdministratorToken|DWord|1|eq:1|Key not found|'User Account Control: Admin Approval Mode for the Built-in Administrato...
2587|UAC|A|REG|CV\System|ConsentPromptBehaviorAdmin|DWord|2|in:1,2|Prompt for consent for non-Windows binaries (5)|'User Account Control: Behavior of the elevation prompt for administrato...
2605|UAC|A|REG|CV\System|ConsentPromptBehaviorUser|DWord|0|eq:0|Prompt for credentials (3)|'User Account Control: Behavior of the elevation prompt for standard use...
3897|UAC|A|REG|CV\CredUI|EnumerateAdministrators|DWord|0|eq:0|Key not found|'Enumerate administrator accounts on elevation' setting
8145|UAC|A|REG|CV\System|InactivityTimeoutSecs|DWord|900|range:1-900|Key not found|Security Options 'Interactive logon: Machine inactivity limit' setting (...
8176|UAC|A|REG|P\Windows\System|DontEnumerateConnectedUsers|DWord|1|eq:1|Key not found|'Do not enumerate connected users on domain-joined computers' setting
8399|UAC|A|REG|P\Windows\System|DisableLockScreenAppNotifications|DWord|1|eq:1|Key not found|'Turn off app notifications on the lock screen'
8425|UAC|A|REG|P\Windows\CredUI|DisablePasswordReveal|DWord|1|eq:1|Key not found|"Do not display the password reveal button"
9003|UAC|A|REG|P\Windows\Personalization|NoLockScreenCamera|DWord|1|eq:1|Key not found|'Lock screen camera' setting
9004|UAC|A|REG|P\Windows\Personalization|NoLockScreenSlideshow|DWord|1|eq:1|Key not found|'Lock screen slide show' setting
9008|UAC|A|REG|P\Windows\System|DontDisplayNetworkSelectionUI|DWord|1|eq:1|Not Configured|'Do not display network selection UI' setting
9009|UAC|A|REG|CV\System|MSAOptional|DWord|1|eq:1|Not Configured|'Allow Microsoft accounts to be optional' setting
9024|UAC|C|REG|CV\System|LocalAccountTokenFilterPolicy|DWord|0|eq:0|Disabled (1)|'Apply UAC restrictions to local accounts on network logons' settings
11194|UAC|A|REG|P\Windows\System|BlockUserFromShowingAccountDetailsOnSignin|DWord|1|eq:1|Not Configured|'Block user from showing account details on sign-in' setting
12015|UAC|A|REG|P\MicrosoftAccount|DisableUserAuth|DWord|1|eq:1|Not Configured|'Block all consumer Microsoft account user authentication' (DisableUserA...
25356|UAC|A|REG|CV\System|EnableMPR|DWord|0|eq:0|Not Configured|'transmission of the user's password in the content of MPR notifications...
30186|UAC|C|REG|CV\System\SAM|SamrChangeUserPasswordApiPolicy|DWord|1|eq:1|Key not found|'Configure SAM change password RPC methods policy' setting on the host
1183|SYS|A|REG|CV\Explorer|NoDriveTypeAutoRun|DWord|255|eq:255|Key not found|'Disable Autorun for all drives' setting for the HKLM key (also QID 105170)
10007|SYS|A|REG|CV\Explorer|NoAutorun|DWord|1|eq:1|Not Configured|'default behavior for AutoRun'
QID105171|SYS|A|REG|HKU\.DEFAULT\Software\Microsoft\Windows\CurrentVersion\Policies\Explorer|NoDriveTypeAutoRun|DWord|255|eq:255|Not set|QID 105171 Autoplay not disabled for Default User
10006|SYS|A|REG|P\Windows\Explorer|NoAutoplayfornonVolume|DWord|1|eq:1|Not Configured|'Disallow Autoplay for non-volume devices' setting
1458|SYS|A|REG|CCS\Control\Session Manager|SafeDllSearchMode|DWord|1|eq:1|Key not found|'MSS: (SafeDllSearchMode) Enable Safe DLL search mode (recommended)' set...
2607|SYS|A|REG|P\Windows\Network Connections|NC_ShowSharedAccessUI|DWord|0|eq:0|Key not found|'Prohibit use of Internet Connection Sharing on your DNS domain network'...
2616|SYS|A|REG|P\Windows\Network Connections|NC_AllowNetBridge_NLA|DWord|0|eq:0|Not Configured|'Prohibit installation and configuration of Network Bridge on the DNS do...
10081|SYS|A|REG|P\Windows\Network Connections|NC_StdDomainUserSetLocation|DWord|1|eq:1|Not Configured|'Require domain users to elevate when setting a network's location' setting
2612|SYS|A|REG|P\Internet Explorer\Feeds|DisableEnclosureDownload|DWord|1|eq:1|Key not found|'Turn off downloading of enclosures' setting (Internet Explorer)
2621|SYS|A|REG|P\Windows\Explorer|NoHeapTerminationOnCorruption|DWord|0|eq:0|Not configured|'Turn off heap termination on corruption' setting
8273|SYS|A|REG|P\Windows\Explorer|NoDataExecutionPrevention|DWord|0|eq:0|Key not found|'Turn off Data Execution Prevention for Explorer' setting
3920|SYS|A|REG|CV\Explorer|NoWebServices|DWord|1|eq:1|Key not found|'Turn off Internet download for Web publishing and online ordering wizar...
4119|SYS|A|REG|P\Windows\Windows Search|AllowIndexingEncryptedStoresOrItems|DWord|0|eq:0|Key not found|'Allow indexing of encrypted files' setting
8188|SYS|A|REG|CCS\Policies\EarlyLaunch|DriverLoadPolicy|DWord|3|eq:3|Key not found|'Boot-Start Driver Initialization Policy' setting
8274|SYS|A|REG|P\Windows\System|EnableSmartScreen|DWord|1|eq:1|Key not found|'Configure Windows Defender SmartScreen' setting
13343|SYS|B|REG|P\Windows\System|ShellSmartScreenLevel|String|Block|eq:Block|Registry not found|'Configure Windows Defender SmartScreen - Pick one of the following' set...
13344|SYS|A|REG|P\Windows Defender Security Center\App and Browser protection|DisallowExploitProtectionOverride|DWord|1|eq:1|Registry Not Found|'Prevent users from modifying settings' setting for Windows Defender Exp...
10087|SYS|A|REG|P\W32Time\TimeProviders\NtpClient|Enabled|DWord|1|eq:1|Not Configured|'Enable Windows NTP Client' setting
10098|SYS|A|REG|P\InputPersonalization|AllowInputPersonalization|DWord|0|eq:0|Not Configured|'Allow Input Personalization' / 'Allow users to enable online speech rec...
10348|SYS|A|REG|P\Windows\DataCollection|DoNotShowFeedbackNotifications|DWord|1|eq:1|Not Configured|'Do not show feedback notifications' setting
23206|SYS|A|REG|P\Windows\DataCollection|AllowTelemetry|DWord|1|in:0,1|Key Not Found|'Allow Diagnostic Data' setting
10377|SYS|A|REG|P\Biometrics\FacialFeatures|EnhancedAntiSpoofing|DWord|1|eq:1|Not Configured|'Use enhanced anti-spoofing when available' setting
11034|SYS|A|REG|P\Windows\Device Metadata|PreventDeviceMetadataFromNetwork|DWord|1|eq:1|Not Configured|Prevent automatic download of applications associated with device metada...
11193|SYS|A|REG|P\Windows\System|EnableCdp|DWord|0|eq:0|Not Configured|'Continue experiences on this device' setting
11198|SYS|A|REG|P\WindowsInkWorkspace|AllowWindowsInkWorkspace|DWord|0|in:0,1|Not Configured|'Allow Windows Ink Workspace' setting
13968|SYS|A|REG|P\Windows\WindowsUpdate|ManagePreviewBuildsPolicyValue|DWord|1|eq:1|Key not found|'Manage preview builds: Set the behavior of receiving preview builds' se...
14414|SYS|A|REG|P\Windows\Kernel DMA Protection|DeviceEnumerationPolicy|DWord|0|eq:0|Key not found|'Enumeration policy for external devices incompatible with Kernel DMA Pr...
17241|SYS|A|REG|P\Windows\WcmSvc\GroupPolicy|fMinimizeConnections|DWord|3|eq:3|Key Not Found|'Minimize the number of simultaneous connections to the Internet or a Wi...
17242|SYS|A|REG|P\Windows\Connect|RequirePinForPairing|DWord|1|in:1,2|Key Not Found|'Require pin for pairing' Enabled 'First Time OR Always' setting
23128|SYS|A|REG|P\Windows\CloudContent|DisableConsumerAccountStateContent|DWord|1|eq:1|Key Not Found|'Turn off cloud consumer account state content' setting
25901|SYS|A|REG|P\Windows\AppInstaller|EnableExperimentalFeatures|DWord|0|eq:0|Not Configured|'Enable App Installer Experimental Features' setting
25902|SYS|A|REG|P\Windows\AppInstaller|EnableHashOverride|DWord|0|eq:0|Not Configured|'Enable App Installer Hash Override' setting
25903|SYS|A|REG|P\Windows\AppInstaller|EnableMSAppInstallerProtocol|DWord|0|eq:0|Not Configured|'Enable App Installer ms-appinstaller protocol' setting
30182|SYS|A|REG|P\Windows\AppInstaller|EnableLocalArchiveMalwareScanOverride|DWord|0|eq:0|Key not found|'Enable App Installer Local Archive Malware Scan Override' setting on th...
30183|SYS|A|REG|P\Windows\AppInstaller|EnableBypassCertificatePinningForMicrosoftStore|DWord|0|eq:0|Key not found|'Enable App Installer Microsoft Store Source Certificate Validation Bypa...
30172|SYS|A|REG|P\Windows\Appx|DisablePerUserUnsignedPackagesByDefault|DWord|1|eq:1|Key not found|'Not allow per-user unsigned packages to install by default' setting on ...
25951|SYS|A|REG|HKLM\SOFTWARE\Microsoft\Cryptography\Wintrust\Config|EnableCertPaddingCheck|DWord|1|eq:1|Setting not found|'EnableCertPaddingCheck' setting (also QID 378332)
QID378332|SYS|A|REG|HKLM\SOFTWARE\Wow6432Node\Microsoft\Cryptography\Wintrust\Config|EnableCertPaddingCheck|DWord|1|eq:1|Not set|QID 378332 WinVerifyTrust padding check (32-bit key)
27616|SYS|A|REG|P\Windows\Group Policy\{827D319E-6EAC-11D2-A4EA-00C04F79F83A}|NoBackgroundPolicy|DWord|0|eq:0|Key not found|'Configure security policy processing: Do not apply during periodic back...
27617|SYS|A|REG|P\Windows\Group Policy\{827D319E-6EAC-11D2-A4EA-00C04F79F83A}|NoGPOListChanges|DWord|0|eq:0|Key not found|'Configure security policy processing: Process even if the Group Policy ...
3922|PRN|A|REG|P\Windows NT\Printers|DisableWebPnPDownload|DWord|1|eq:1|Key not found|'Turn off downloading of print drivers over HTTP' setting
21711|PRN|A|REG|P\Windows NT\Printers|RegisterSpoolerRemoteRpcEndPoint|DWord|2|eq:2|Setting not found|'Allow Print Spooler to accept client connections' group policy setting
19070|PRN|A|REG|P\Windows NT\Printers\PointAndPrint|NoWarningNoElevationOnInstall|DWord|0|eq:0|Key Not Found|'Point and Print Restrictions: When installing drivers for a new connect...
19071|PRN|A|REG|P\Windows NT\Printers\PointAndPrint|UpdatePromptSettings|DWord|0|eq:0|Key Not Found|'Point and Print Restrictions: When updating drivers for an existing con...
25338|PRN|A|REG|P\Windows NT\Printers|RedirectionGuardPolicy|DWord|1|eq:1|Not Configured or Disabled|'Configure Redirection Guard' setting
25340|PRN|A|REG|P\Windows NT\Printers|CopyFilesPolicy|DWord|1|eq:1|Disabled or Not Configured|'Manage processing of Queue-specific files' setting
25348|PRN|A|REG|P\Windows NT\Printers\RPC|RpcUseNamedPipeProtocol|DWord|0|eq:0|Disabled or Not Configured|'Configure RPC connection settings: Protocol to use for outgoing RPC con...
25359|PRN|A|REG|P\Windows NT\Printers\RPC|ForceKerberosForRpc|DWord|0|in:0,1|Disabled or not configured|'Authentication protocol to use for incoming RPC connections' setting
25360|PRN|A|REG|P\Windows NT\Printers\RPC|RpcAuthentication|DWord|0|eq:0|Disabled or Not Configured|'Use authentication for outgoing RPC over named pipes connections' setting
25361|PRN|A|REG|P\Windows NT\Printers\RPC|RpcProtocols|DWord|5|eq:5|Not Configured or Disabled|'Protocols to allow for incoming RPC connections' setting
25362|PRN|A|REG|P\Windows NT\Printers\RPC|RpcTcpPort|DWord|0|eq:0|Not Configured or Disabled|'Configure RPC over TCP port' setting
10472|VBS|C|REG|P\Windows\DeviceGuard|EnableVirtualizationBasedSecurity|DWord|1|eq:1|Not Configured|'Turn On Virtualization Based Security' setting
10473|VBS|C|REG|P\Windows\DeviceGuard|LsaCfgFlags|DWord|1|eq:1|Not Configured|'Turn On Virtualization Based Security (Credential Guard Configuration)'...
10474|VBS|C|REG|P\Windows\DeviceGuard|HypervisorEnforcedCodeIntegrity|DWord|1|eq:1|Not Configured|'Turn On Virtualization Based Security (Enable Virtualization Based Prot...
10475|VBS|C|REG|P\Windows\DeviceGuard|RequirePlatformSecurityFeatures|DWord|1|in:1,3|Not Configured|'Turn On Virtualization Based Security (Select Platform Security Level)'...
13918|VBS|C|REG|P\Windows\DeviceGuard|HVCIMATRequired|DWord|1|eq:1|Key not found|'Turn On Virtualization Based Security: Require UEFI Memory Attributes T...
16104|VBS|C|REG|P\Windows\DeviceGuard|ConfigureSystemGuardLaunch|DWord|1|eq:1|Key Not found|'Turn On Virtualization Based Security (Secure Launch Configuration)' GP...
31035|VBS|C|REG|P\Windows\System|RunAsPPL|DWord|1|eq:1|Not Configured|'Configures LSASS to run as a protected process' setting
26137|LAPS|C|REG|CV\LAPS|PasswordLength|DWord|15|ge:15|Key Not Found|Password (PasswordLength) setting
26138|LAPS|C|REG|CV\LAPS|PasswordComplexity|DWord|4|in:4,5,6,7,8|Key Not Found|password (PasswordComplexity) setting
26139|LAPS|C|REG|CV\LAPS|PostAuthenticationActions|DWord|3|in:3,5,11|Key Not Found|Post-authentication actions (PostAuthenticationActions) setting
26140|LAPS|C|REG|CV\LAPS|PostAuthenticationResetDelay|DWord|8|range:1-8|Key Not Found|post-authentication actions (PostAuthenticationResetDelay) setting
26144|LAPS|C|REG|CV\LAPS|ADPasswordEncryptionEnabled|DWord|1|eq:1|Key Not Found|enable password encryption setting
26147|LAPS|C|REG|CV\LAPS|BackupDirectory|DWord|2|in:1,2|Key Not Found|password backup directory setting
26148|LAPS|C|REG|CV\LAPS|PasswordExpirationProtectionEnabled|DWord|1|eq:1|Key Not Found|Do not allow password expiration time longer than required by policy set...
26149|LAPS|C|REG|CV\LAPS|PasswordAgeDays|DWord|30|le:30|Key Not Found|password (PasswordAgeDays) setting
9305|USR|A|USR|Software\Microsoft\Windows\CurrentVersion\Policies\Attachments|ScanWithAntiVirus|DWord|3|eq:3|Not set (every user profile)|'Notify antivirus programs when opening attachments' configuration [For ...
9830|USR|A|USR|Software\Microsoft\Windows\CurrentVersion\Policies\Explorer|NoInplaceSharing|DWord|1|eq:1|Not set (every user profile)|'Prevent users from sharing files within their profile' setting
9842|USR|A|USR|Software\Policies\Microsoft\Windows\CurrentVersion\PushNotifications|NoToastApplicationNotificationOnLockScreen|DWord|1|eq:1|Not set (every user profile)|'Turn off toast notifications on the lock screen' setting
11203|USR|A|USR|Software\Policies\Microsoft\Windows\CloudContent|DisableThirdPartySuggestions|DWord|1|eq:1|Not set (every user profile)|'Do not suggest third-party content in Windows spotlight' setting
11211|USR|A|USR|Software\Policies\Microsoft\Windows\CloudContent|ConfigureWindowsSpotlight|DWord|2|eq:2|Not set (every user profile)|'Configure Windows spotlight on Lock Screen' setting
23138|USR|A|USR|Software\Policies\Microsoft\Windows\CloudContent|DisableSpotlightCollectionOnDesktop|DWord|1|eq:1|Not set (every user profile)|'Turn off Spotlight collection on Desktop' setting
'@
$Cats = @{ ACC='1 Accounts & passwords'; URA='2 User rights'; AUD='3 Audit & event logs'; NET='4 Network, SMB & NTLM'; RDP='5 Remote Desktop'; FW='6 Windows Firewall'; UAC='7 UAC & sign-in screen'; SYS='8 Windows policies'; PRN='9 Print spooler & RPC'; VBS='10 Device Guard / LSA protection'; LAPS='11 LAPS'; USR='12 Per-user settings' }
$Spec = @($SpecText -split "`r?`n" | Where-Object { $_.Trim() } | ForEach-Object {
    $p = $_ -split '\|'
    $path = $p[4]
    foreach ($t in @(@('TS\', 'HKLM\SOFTWARE\Policies\Microsoft\Windows NT\Terminal Services\'), @('FWP\', 'HKLM\SOFTWARE\Policies\Microsoft\WindowsFirewall\'), @('P\', 'HKLM\SOFTWARE\Policies\Microsoft\'), @('CV\', 'HKLM\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\'), @('CCS\', 'HKLM\SYSTEM\CurrentControlSet\'))) {
        if ($path.StartsWith($t[0])) { $path = $t[1] + $path.Substring($t[0].Length); break }
    }
    if ($path -eq 'TS') { $path = 'HKLM\SOFTWARE\Policies\Microsoft\Windows NT\Terminal Services' }
    [pscustomobject]@{ Id=$p[0]; Cat=$Cats[$p[1]]; Tier=$p[2]; Kind=$p[3]; Path=$path; Name=$p[5]; Type=$p[6]; Set=$p[7]; Check=$p[8]; Reported=$p[9]; Title=$p[10] }
})

# ---------------- helpers ----------------
$SidNames = @{ 'S-1-5-32-544'='Administrators'; 'S-1-5-32-551'='Backup Operators'; 'S-1-5-32-545'='Users'; 'S-1-1-0'='Everyone'; 'S-1-5-11'='Authenticated Users'; 'S-1-5-32-546'='Guests'; 'S-1-5-113'='Local account'; 'S-1-5-114'='Local account and member of Administrators group'; 'S-1-5-32-555'='Remote Desktop Users' }
function Get-SidName($s) {
    if ($SidNames[$s]) { return $SidNames[$s] }
    if ($s -notlike 'S-1-*') { return $s }
    try { (New-Object Security.Principal.SecurityIdentifier $s).Translate([Security.Principal.NTAccount]).Value } catch { $s }
}
function Show-Sids($list) { $t = @("$list" -split ',' | Where-Object { $_ } | ForEach-Object { Get-SidName $_ }); if ($t) { $t -join ', ' } else { 'No one' } }
function Get-RegHive($path) {
    if ($path -like 'HKU\*') { return @([Microsoft.Win32.Registry]::Users, $path.Substring(4)) }
    return @([Microsoft.Win32.Registry]::LocalMachine, $path.Substring(5))
}
function Read-RegValue($path, $name) {
    $h = Get-RegHive $path; $k = $h[0].OpenSubKey($h[1])
    if (-not $k) { return $null }
    try { $v = $k.GetValue($name, $null, 'DoNotExpandEnvironmentNames'); if ($null -eq $v) { $null } else { [pscustomobject]@{ Value = "$v"; Kind = "$($k.GetValueKind($name))" } } } finally { $k.Close() }
}
function Write-RegValue($path, $name, $type, $value) {
    $h = Get-RegHive $path; $k = $h[0].CreateSubKey($h[1])
    try { if ($type -eq 'DWord') { $k.SetValue($name, [int]$value, [Microsoft.Win32.RegistryValueKind]::DWord) } else { $k.SetValue($name, "$value", [Microsoft.Win32.RegistryValueKind]$type) } } finally { $k.Close() }
}
function Remove-RegValue($path, $name) {
    $h = Get-RegHive $path; $k = $h[0].OpenSubKey($h[1], $true)
    if ($k) { try { $k.DeleteValue($name, $false) } finally { $k.Close() } }
}
function Test-Value($cur, $check) {
    if ($null -eq $cur -or "$cur".Trim() -eq '') { return $false }
    $c = "$cur".Trim(); $n = 0L
    if ($check -like 'eq:*') { return $c -eq $check.Substring(3) }
    if ($check -like 'in:*') { return @($check.Substring(3) -split ',') -contains $c }
    if ($check -like 'ge:*') { return [long]::TryParse($c, [ref]$n) -and $n -ge [long]$check.Substring(3) }
    if ($check -like 'le:*') { return [long]::TryParse($c, [ref]$n) -and $n -le [long]$check.Substring(3) }
    if ($check -like 'range:*') { $r = $check.Substring(6) -split '-'; return [long]::TryParse($c, [ref]$n) -and $n -ge [long]$r[0] -and $n -le [long]$r[1] }
    if ($check -eq 'any') { return $true }
    if ($check -eq 'unc') { return ($c -match 'RequireMutualAuthentication=1') -and ($c -match 'RequireIntegrity=1') -and ($c -match 'RequirePrivacy=1') }
    return $false
}
function Show-Expected($i) {
    switch ($i.Kind) {
        'URA'  { return 'Only: ' + (Show-Sids $i.Set) }
        'DENY' { return 'Includes: ' + (Show-Sids $i.Set) }
        'AUD'  { return @('No auditing', 'Success (or S+F)', 'Failure (or S+F)', 'Success and Failure')[[int]$i.Set] }
        'NAME' { return 'Renamed' }
    }
    $c = $i.Check
    if ($c -like 'eq:*') { return $c.Substring(3) }
    if ($c -like 'in:*') { return 'One of ' + $c.Substring(3) }
    if ($c -like 'ge:*') { return '>= ' + $c.Substring(3) }
    if ($c -like 'le:*') { return '<= ' + $c.Substring(3) }
    if ($c -like 'range:*') { return $c.Substring(6) }
    if ($c -eq 'any') { return 'Any text' }
    return $i.Set
}
function Get-SecPol {
    $f = "$CR\secpol_export.inf"
    secedit /export /cfg $f /areas SECURITYPOLICY USER_RIGHTS /quiet | Out-Null
    if (-not (Test-Path $f)) { throw 'secedit export failed. Open PowerShell as Administrator.' }
    $h = @{}
    foreach ($l in Get-Content $f) {
        if ($l -match '^\s*(\w+)\s*=\s*(.*)$') { $h[$Matches[1]] = (($Matches[2] -split ',' | ForEach-Object { $_.Trim().TrimStart('*') } | Where-Object { $_ }) -join ',') }
    }
    Remove-Item $f -Force; $h
}
function Set-SecPol($access, $rights) {
    $f = "$CR\secpol_set.inf"; $db = "$CR\secpol_set.sdb"
    $l = @('[Unicode]', 'Unicode=yes', '[Version]', 'signature="$CHICAGO$"', 'Revision=1')
    if ($access.Count) { $l += '[System Access]'; foreach ($k in $access.Keys) { $l += "$k = $($access[$k])" } }
    if ($rights.Count) { $l += '[Privilege Rights]'; foreach ($k in $rights.Keys) { $l += "$k = " + ((@($rights[$k] -split ',' | Where-Object { $_ } | ForEach-Object { if ($_ -like 'S-1-*') { "*$_" } else { $_ } })) -join ',') } }
    $l | Set-Content $f -Encoding Unicode
    secedit /configure /db $db /cfg $f /areas SECURITYPOLICY USER_RIGHTS /quiet | Out-Null
    $rc = $LASTEXITCODE
    Remove-Item $f, $db, "$CR\secpol_set.jfm" -Force -ErrorAction SilentlyContinue
    if ($rc -ne 0) { throw "secedit configure failed (code $rc). See C:\Windows\security\logs\scesrv.log" }
}
function Get-AuditBits($guid) {
    $row = auditpol /get /subcategory:$guid /r | Where-Object { $_ } | ConvertFrom-Csv | Select-Object -First 1
    $t = "$($row.'Inclusion Setting')"; $n = 0
    if ($t -match 'Success') { $n += 1 }; if ($t -match 'Failure') { $n += 2 }; $n
}
function Set-AuditBits($guid, $bits) {
    $s = if ($bits -band 1) { 'enable' } else { 'disable' }; $f = if ($bits -band 2) { 'enable' } else { 'disable' }
    auditpol /set /subcategory:$guid /success:$s /failure:$f | Out-Null
    if ($LASTEXITCODE -ne 0) { throw "auditpol failed for $guid" }
}
function Get-Profiles {
    $l = @(Get-ChildItem 'Registry::HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows NT\CurrentVersion\ProfileList' | Where-Object { $_.PSChildName -match '^S-1-5-21-' } | ForEach-Object {
        [pscustomobject]@{ Sid = $_.PSChildName; Path = (Get-ItemProperty -LiteralPath $_.PSPath).ProfileImagePath; User = (Get-SidName $_.PSChildName) } })
    $l + [pscustomobject]@{ Sid = 'DEFAULT'; Path = "$env:SystemDrive\Users\Default"; User = 'Default profile (new users)' }
}
function Invoke-InHive($prof, [scriptblock]$Do) {
    if ($prof.Sid -ne 'DEFAULT' -and (Test-Path "Registry::HKEY_USERS\$($prof.Sid)")) { return (& $Do "HKU\$($prof.Sid)") }
    $dat = Join-Path $prof.Path 'NTUSER.DAT'
    if (-not (Test-Path -LiteralPath $dat)) { return 'NO-HIVE' }
    reg load 'HKU\CR2768_TMP' "$dat" 2>$null | Out-Null
    if ($LASTEXITCODE -ne 0) { return 'NO-HIVE' }
    try { & $Do 'HKU\CR2768_TMP' } finally { [gc]::Collect(); [gc]::WaitForPendingFinalizers(); Start-Sleep -Milliseconds 300; reg unload 'HKU\CR2768_TMP' 2>$null | Out-Null }
}
function Get-FwProfile($path) {
    $n = if ($path -match 'DomainProfile') { 'Domain' } elseif ($path -match 'PrivateProfile') { 'Private' } else { 'Public' }
    Get-NetFirewallProfile -PolicyStore ActiveStore -Name $n
}

# ---------------- compliance state ----------------
function Get-ComplianceState {
    $sec = Get-SecPol
    $profiles = Get-Profiles
    foreach ($i in $Spec) {
        $cur = $null; $show = ''; $ok = $false; $note = ''
        switch ($i.Kind) {
            'REG' {
                $r = Read-RegValue $i.Path $i.Name
                $cur = if ($r) { $r.Value } else { $null }
                $ok = Test-Value $cur $i.Check
                $show = if ($null -eq $cur) { 'Not set' } else { $cur }
            }
            'SEC' { $cur = $sec[$i.Path]; $ok = Test-Value $cur $i.Check; $show = if ($cur) { $cur } else { 'Not set' } }
            'URA' {
                $cur = "$($sec[$i.Path])"
                $extra = @($cur -split ',' | Where-Object { $_ -and (@($i.Set -split ',') -notcontains $_) })
                $ok = $extra.Count -eq 0; $show = Show-Sids $cur
                $odd = @($extra | Where-Object { -not $SidNames[$_] })
                if ($odd) { $note = 'Other account has this right: ' + (Show-Sids ($odd -join ',')) + ' - not removed automatically' }
            }
            'DENY' {
                $cur = "$($sec[$i.Path])"
                $miss = @($i.Set -split ',' | Where-Object { @($cur -split ',') -notcontains $_ })
                $ok = $miss.Count -eq 0; $show = Show-Sids $cur
            }
            'AUD' {
                $cur = Get-AuditBits $i.Path
                $ok = Test-Value "$cur" $i.Check
                $show = @('No auditing', 'Success', 'Failure', 'Success and Failure')[[int]$cur]
            }
            'NAME' {
                $u = Get-LocalUser | Where-Object { $_.SID.Value -like "*-$($i.Path)" } | Select-Object -First 1
                $cur = "$($u.Name)"; $ok = $cur -and ($cur -notin 'Guest', 'Administrator'); $show = $cur
            }
            'USR' {
                $vals = @(); $bad = @()
                foreach ($pr in $profiles) {
                    $v = Invoke-InHive $pr { param($root) $r = Read-RegValue "$root\$($i.Path)" $i.Name; if ($r) { $r.Value } else { $null } }
                    if ($v -eq 'NO-HIVE') { continue }
                    $vals += [pscustomobject]@{ Sid = $pr.Sid; User = $pr.User; Value = $v }
                    if (-not (Test-Value $v $i.Check)) { $bad += $pr.User }
                }
                $cur = $vals; $ok = $bad.Count -eq 0
                $show = if ($ok) { "Set for all $($vals.Count) profiles" } else { "Not set for: $($bad -join ', ')" }
            }
        }
        $st = 'OK'
        if (-not $ok) {
            $st = 'TO FIX'
            if ($i.Tier -eq 'C') { $st = 'DECISION' }
            if ($i.Tier -eq 'F') {
                $fp = Get-FwProfile $i.Path
                $live = if ($i.Name -eq 'EnableFirewall') { "$($fp.Enabled)" -eq 'True' } else { ("$($fp.Enabled)" -eq 'True') -and ("$($fp.DefaultInboundAction)" -in 'Block', 'NotConfigured') }
                if (-not $live) { $st = 'DECISION'; $note = "Firewall $($fp.Name) profile is OFF or allows inbound now. Setting this changes traffic. Needs a decision." }
            }
            if ($st -eq 'TO FIX' -and $note -like 'Other account*') { $st = 'DECISION' }
        }
        [pscustomobject]@{ I = $i; Cur = $cur; Show = $show; St = $st; Note = $note }
    }
}

# ---------------- software (VA) state ----------------
$GoMin = @{ 'stdlib'='1.26.11'; 'golang.org/x/crypto'='0.56.0'; 'golang.org/x/net'='0.62.0'; 'golang.org/x/text'='0.41.0'; 'golang.org/x/sys'='0.44.0'; 'google.golang.org/grpc'='1.83.1'; 'go.opentelemetry.io/otel/sdk'='1.47.0'; 'github.com/go-jose/go-jose/v4'='4.1.6'; 'github.com/moby/buildkit'='0.31.2'; 'github.com/go-git/go-git/v5'='5.19.2'; 'github.com/klauspost/compress'='1.18.7'; 'github.com/prometheus/prometheus'='0.311.3'; 'github.com/go-openapi/swag/jsonutils'='0.27.1'; 'github.com/andybalholm/brotli'='1.2.7'; 'go.opentelemetry.io/otel/exporters/otlp/otlptrace'='0.0.0'; 'golang.org/x/mod'='0.0.0' }
$GoFiles = @(
    ,@("${env:ProgramFiles(x86)}\Google\Cloud SDK\google-cloud-sdk\bin\gcloud-crc32c.exe", 'Google Cloud SDK', 'Go 1.26.6')
    ,@("$env:ProgramFiles\AzureConnectedMachineAgent\arcproxy.exe", 'Azure Arc agent', 'Go 1.25.14')
    ,@("$env:ProgramFiles\AzureConnectedMachineAgent\azcmagent.exe", 'Azure Arc agent', 'Go 1.25.14')
    ,@("$env:ProgramFiles\AzureConnectedMachineAgent\himds.exe", 'Azure Arc agent', 'Old Go libraries')
    ,@("$env:ProgramFiles\Google\Cloud Operations\Ops Agent\bin\google-cloud-metrics-agent_windows_amd64.exe", 'Google Ops Agent', 'Go 1.26.1')
    ,@("$env:ProgramFiles\Google\Cloud Operations\Ops Agent\bin\google-cloud-ops-agent-wrapper.exe", 'Google Ops Agent', 'Go 1.26.10')
    ,@("$env:ProgramFiles\Google\Cloud Operations\Ops Agent\bin\google-cloud-ops-agent.exe", 'Google Ops Agent', 'Old Go libraries')
    ,@("$env:ProgramFiles\Google\Compute Engine\agent\GCEAuthorizedKeys.exe", 'Google guest agent', 'Old Go libraries')
    ,@("$env:ProgramFiles\Google\Compute Engine\agent\GCEAuthorizedKeysCommand.exe", 'Google guest agent', 'Old Go libraries')
    ,@("$env:ProgramFiles\Google\Compute Engine\agent\GCEAuthorizedKeysNew.exe", 'Google guest agent', 'Go 1.26.5')
    ,@("$env:ProgramFiles\Google\Compute Engine\agent\GCEMetadataScriptRunner.exe", 'Google guest agent', 'Go 1.26.5')
    ,@("$env:ProgramFiles\Google\Compute Engine\agent\GCEWindowsAgent.exe", 'Google guest agent', 'Go 1.26.5')
    ,@("$env:ProgramFiles\Google\Compute Engine\agent\GCEWindowsAgentManager.exe", 'Google guest agent', 'Old Go libraries')
    ,@("$env:ProgramFiles\Google\Compute Engine\agent\GCEWindowsCompatManager.exe", 'Google guest agent', 'Old Go libraries')
    ,@("$env:ProgramFiles\Google\Compute Engine\agent\ggactl_plugin.exe", 'Google guest agent', 'Go 1.26.5')
    ,@("$env:ProgramFiles\Google\Compute Engine\agent\GuestAgentCorePlugin\CorePlugin.exe", 'Google guest agent', 'Go 1.26.5')
    ,@("$env:ProgramFiles\Google\Compute Engine\agent\GuestTelemetryExtension\GuestTelemetry.exe", 'Google guest agent', 'Go 1.26.5')
    ,@("$env:ProgramFiles\Google\Compute Engine\metadata_scripts\GCECompatMetadataScripts.exe", 'Google guest agent', 'Old Go libraries')
    ,@("$env:ProgramFiles\Google\Compute Engine\metadata_scripts\GCEMetadataScripts.exe", 'Google guest agent', 'Go 1.26.2')
    ,@("$env:ProgramFiles\Google\Compute Engine\tools\certgen.exe", 'Google guest agent', 'Go 1.25.3')
    ,@("$env:ProgramFiles\Google\OSConfig\google_osconfig_agent.exe", 'Google OS Config agent', 'Go 1.25.5')
    ,@("$env:ProgramData\GooGet\googet.exe", 'Google GooGet', 'Go 1.26.2')
)
function ConvertTo-Ver($s) {
    $s = "$s".Trim() -replace '^v', '' -replace '^go', ''
    if ($s -match '^(\d+(\.\d+){0,3})') { $s = $Matches[1] } else { $s = '0' }
    $p = @($s -split '\.' | ForEach-Object { if ($_ -match '^\d+$') { [int]$_ } else { 0 } })
    while ($p.Count -lt 4) { $p += 0 }
    New-Object Version $p[0], $p[1], $p[2], $p[3]
}
function Get-GoBuildInfo([string]$Path) {
    $b = [IO.File]::ReadAllBytes($Path)
    $m = [byte[]](0xff, 0x20, 0x47, 0x6f, 0x20, 0x62, 0x75, 0x69, 0x6c, 0x64, 0x69, 0x6e, 0x66, 0x3a)
    $idx = -1
    for ($x = 0; $x -le $b.Length - 32; $x += 16) {
        if ($b[$x] -eq 0xff -and $b[$x + 1] -eq 0x20 -and $b[$x + 2] -eq 0x47) {
            $ok = $true; for ($j = 3; $j -lt 14; $j++) { if ($b[$x + $j] -ne $m[$j]) { $ok = $false; break } }
            if ($ok) { $idx = $x; break }
        }
    }
    if ($idx -lt 0 -or ($b[$idx + 15] -band 2) -eq 0) { return $null }
    $pos = $idx + 32; $out = @()
    for ($k = 0; $k -lt 2; $k++) {
        $n = 0; $sh = 0
        do { $c = $b[$pos]; $pos++; $n = $n -bor (($c -band 0x7f) -shl $sh); $sh += 7 } while ($c -band 0x80)
        $out += [Text.Encoding]::UTF8.GetString($b, $pos, $n); $pos += $n
    }
    $deps = @{}; $last = $null
    foreach ($line in ($out[1] -split "`n")) {
        $f = $line -split "`t"
        if ($f[0] -eq 'dep' -and $f.Count -ge 3) { $deps[$f[1]] = $f[2]; $last = $f[1] }
        elseif ($f[0] -eq '=>' -and $f.Count -ge 3 -and $last) { $deps[$last] = $f[2] }
    }
    [pscustomobject]@{ Go = ($out[0] -replace '^go', ''); Deps = $deps }
}
function Get-DepsJsonVersion($file, $pkg) {
    if (-not (Test-Path -LiteralPath $file)) { return $null }
    $t = Get-Content -LiteralPath $file -Raw
    if ($t -match ('"' + [regex]::Escape($pkg) + '/([0-9][^"]*)"')) { return $Matches[1] }
    if ($t -match ('"' + [regex]::Escape($pkg) + '"\s*:\s*\{[^}]*?"assemblyVersion"\s*:\s*"([^"]+)"')) { return $Matches[1] }
    $null
}
function Get-SoftwareState {
    $flag = Test-Path "$CR\updated.flag"
    $rows = New-Object System.Collections.Generic.List[object]
    function Add-Sw($id, $cat, $item, $rep, $cur, $req, $st, $note) { $rows.Add([pscustomobject]@{ Id = $id; Cat = $cat; Item = $item; Reported = $rep; Current = $cur; Expected = $req; St = $st; Note = $note; Tier = 'SW' }) }

    # Go programs (Google guest agents, Ops Agent, OS Config, GooGet, Cloud SDK, Azure Arc)
    foreach ($g in $GoFiles) {
        $f = $g[0]; $cat = $g[1]; $rep = $g[2]
        if (-not (Test-Path -LiteralPath $f)) { Add-Sw 'Go libs' $cat (Split-Path $f -Leaf) $rep 'File not found (removed)' 'Not present or fixed' 'OK' $f; continue }
        try { $bi = Get-GoBuildInfo $f } catch { $bi = $null }
        if (-not $bi) { Add-Sw 'Go libs' $cat (Split-Path $f -Leaf) $rep 'Cannot read Go build info' 'stdlib >= 1.26.11' 'CHECK' $f; continue }
        $bad = @()
        if ((ConvertTo-Ver $bi.Go) -lt (ConvertTo-Ver $GoMin['stdlib'])) { $bad += "stdlib $($bi.Go)" }
        foreach ($d in $bi.Deps.Keys) { if ($GoMin.ContainsKey($d) -and $GoMin[$d] -ne '0.0.0' -and (ConvertTo-Ver $bi.Deps[$d]) -lt (ConvertTo-Ver $GoMin[$d])) { $bad += "$(($d -split '/')[-1]) $($bi.Deps[$d])" } }
        $st = if (-not $bad) { 'OK' } elseif ($flag) { 'VENDOR' } else { 'TO FIX' }
        $cur = if ($bad) { 'Old: ' + ($bad -join ', ') } else { "Go $($bi.Go), libraries OK" }
        Add-Sw 'Go libs' $cat (Split-Path $f -Leaf) $rep $cur 'Go >= 1.26.11 + fixed libraries' $st $f
    }
    # Cloud SDK bundled Python
    $bp = "${env:ProgramFiles(x86)}\Google\Cloud SDK\google-cloud-sdk\platform\bundledpython"
    if (Test-Path "$bp\python.exe") {
        $v = (Get-Item "$bp\python.exe").VersionInfo.ProductVersion
        $st = if ((ConvertTo-Ver $v) -gt (ConvertTo-Ver '3.14.7')) { 'OK' } elseif ($flag) { 'VENDOR' } else { 'TO FIX' }
        Add-Sw 'Python 9 CVEs' 'Google Cloud SDK' 'bundled python.exe' '3.14.7' $v 'Newer than 3.14.7' $st $bp
        foreach ($pk in @(@('cryptography', '50.0.0', '46.0.7'), @('setuptools', '84.1.0', '80.10.2'))) {
            $d = @(Get-ChildItem "$bp\Lib" -Directory -Filter "$($pk[0])-*.dist-info" -ErrorAction SilentlyContinue)
            if (-not $d) { $d = @(Get-ChildItem "$bp\Lib\site-packages" -Directory -Filter "$($pk[0])-*.dist-info" -ErrorAction SilentlyContinue) }
            $vers = @($d | ForEach-Object { $_.Name -replace "^$($pk[0])-", '' -replace '\.dist-info$', '' })
            $low = @($vers | Where-Object { (ConvertTo-Ver $_) -lt (ConvertTo-Ver $pk[1]) })
            $st = if (-not $vers -or -not $low) { 'OK' } elseif ($flag) { 'VENDOR' } else { 'TO FIX' }
            Add-Sw 'Pip libs' 'Google Cloud SDK' $pk[0] $pk[2] $(if ($vers) { $vers -join ', ' } else { 'Not found' }) ">= $($pk[1])" $st "$bp\Lib"
        }
    } else { Add-Sw 'Python 9 CVEs' 'Google Cloud SDK' 'bundled python.exe' '3.14.7' 'Not installed' 'Not present or fixed' 'OK' '' }
    # Ops Agent JMX jar (guava)
    $jar = "$env:ProgramFiles\Google\Cloud Operations\Ops Agent\bin\opentelemetry-java-contrib-jmx-metrics.jar"
    if (Test-Path -LiteralPath $jar) {
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        $z = [IO.Compression.ZipFile]::OpenRead($jar); $gv = $null
        try { $e = $z.Entries | Where-Object { $_.FullName -eq 'META-INF/maven/com.google.guava/guava/pom.properties' } | Select-Object -First 1
              if ($e) { $sr = New-Object IO.StreamReader($e.Open()); $t = $sr.ReadToEnd(); $sr.Close(); if ($t -match 'version=(\S+)') { $gv = $Matches[1] } } } finally { $z.Dispose() }
        $st = if ($gv -and (ConvertTo-Ver $gv) -ge (ConvertTo-Ver '33.7.2')) { 'OK' } elseif (-not $gv) { 'OK' } elseif ($flag) { 'VENDOR' } else { 'TO FIX' }
        Add-Sw 'QID 5020128' 'Google Ops Agent' 'guava in jmx-metrics.jar' '32.1.1-jre' $(if ($gv) { $gv } else { 'Not inside jar' }) '>= 33.7.2' $st $jar
    }
    # OpenSSL DLLs bundled in programs
    $dlls = @(foreach ($root in @($env:ProgramFiles, ${env:ProgramFiles(x86)}, $env:ProgramData)) { foreach ($flt in 'libcrypto*.dll', 'libssl*.dll') { Get-ChildItem -LiteralPath $root -Recurse -Filter $flt -File -ErrorAction SilentlyContinue } })
    foreach ($d in $dlls) {
        $v = "$($d.VersionInfo.ProductVersion)".Trim(); if (-not $v) { $v = "$($d.VersionInfo.FileVersion)".Trim() }
        $vv = ($v -split '\s')[0]
        $st = if ($vv -match '^(3\.4\.1|3\.5\.7|3\.6\.3)$' -or $vv -match '^(3\.4\.1|3\.5\.7|3\.6\.3)\.') { if ($flag) { 'VENDOR' } else { 'TO FIX' } } else { 'OK' }
        Add-Sw 'OpenSSL CVEs' 'OpenSSL (bundled)' $d.FullName 'Reported 3.4.1 / 3.5.7 / 3.6.3' $vv 'Not 3.4.1 / 3.5.7 / 3.6.3' $st $d.FullName
    }
    if (-not $flag) {
        $want = @('3.5.7', '3.6.3'); if (Test-Path "$env:ProgramFiles\BeyondTrust\Resource Broker") { $want += '3.4.1' }
        $have = @($dlls | ForEach-Object { "$($_.VersionInfo.ProductVersion) $($_.VersionInfo.FileVersion)" }) -join ' '
        foreach ($w in $want) { if ($have -notmatch "(^|[^\d.])$([regex]::Escape($w))(?!\d)") { Add-Sw 'OpenSSL CVEs' 'OpenSSL (bundled)' "OpenSSL $w" "$w reported" 'File not found by this script' 'Not present or fixed' 'CHECK' 'The report gives no file path. Searched Program Files, Program Files (x86) and ProgramData.' } }
    }
    # PowerShell 7
    $pw = "$env:ProgramFiles\PowerShell\7\pwsh.exe"
    if (Test-Path $pw) {
        $v = (Get-Item $pw).VersionInfo.ProductVersion -replace '\s.*$', '' -replace '-.*$', ''
        $pv = ConvertTo-Ver $v; $min = if ($pv.Major -eq 7 -and $pv.Minor -eq 4) { '7.4.22' } elseif ($pv.Major -eq 7 -and $pv.Minor -eq 5) { '7.5.13' } else { '7.6.9' }
        $st = if ($pv -ge (ConvertTo-Ver $min)) { 'OK' } else { 'TO FIX' }
        Add-Sw 'QID 389145, 388978' 'PowerShell 7' 'pwsh.exe' '7.4.20 (7.4 is end of support 10-Nov-2026)' $v '7.4.22 / 7.5.13 / 7.6.9 or later' $st $pw
    }
    # Edge
    $ed = "${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe"
    if (Test-Path $ed) {
        $v = (Get-Item $ed).VersionInfo.ProductVersion
        $st = if ((ConvertTo-Ver $v) -ge (ConvertTo-Ver '158.0.4370.45')) { 'OK' } else { 'TO FIX' }
        Add-Sw 'QID 389844' 'Microsoft Edge' 'msedge.exe' '158.0.4370.33' $v '158.0.4370.45 or later' $st $ed
    }
    # .NET 8
    $net = @()
    foreach ($root in @("$env:ProgramFiles\dotnet\shared", "${env:ProgramFiles(x86)}\dotnet\shared")) {
        foreach ($fw in 'Microsoft.NETCore.App', 'Microsoft.AspNetCore.App', 'Microsoft.WindowsDesktop.App') {
            Get-ChildItem -LiteralPath "$root\$fw" -Directory -ErrorAction SilentlyContinue | Where-Object { $_.Name -like '8.*' } | ForEach-Object { $net += [pscustomobject]@{ Fw = $fw; Ver = $_.Name; Path = $_.FullName } }
        }
    }
    if ($net) {
        foreach ($n in $net) {
            $st = if ((ConvertTo-Ver $n.Ver) -ge (ConvertTo-Ver '8.0.34')) { 'OK' } else { 'TO FIX' }
            Add-Sw 'QID 92512 + .NET libs' '.NET 8 runtime' "$($n.Fw) $(if ($n.Path -like '*(x86)*') { 'x86' } else { 'x64' })" '8.0.33' $n.Ver '8.0.34 (last .NET 8 patch)' $st $n.Path
            if ($n.Fw -eq 'Microsoft.AspNetCore.App') {
                $dj = Join-Path $n.Path 'Microsoft.AspNetCore.App.deps.json'
                $pk = if ($n.Path -like '*(x86)*') { 'Microsoft.AspNetCore.App.Runtime.win-x86' } else { 'Microsoft.AspNetCore.App.Runtime.win-x64' }
                $dv = Get-DepsJsonVersion $dj $pk
                if ($dv) {
                    $st = if ((ConvertTo-Ver $dv) -ge (ConvertTo-Ver '8.0.34')) { 'OK' } elseif ((ConvertTo-Ver $n.Ver) -ge (ConvertTo-Ver '8.0.34')) { 'VENDOR' } else { 'TO FIX' }
                    Add-Sw 'ASP.NET GHSA (19 QIDs)' '.NET 8 runtime' "$pk in deps.json" '8.0.23.53103' $dv '>= 8.0.34' $st $dj
                }
            }
        }
        Add-Sw 'QID 106410' '.NET 8 runtime' '.NET 8 end of life (10-Nov-2026)' '.NET 8 installed' (($net | ForEach-Object { $_.Ver } | Sort-Object -Unique) -join ', ') 'No .NET 8 (move app to .NET 10)' 'VENDOR' 'Stays until BeyondTrust runs on .NET 10 and .NET 8 is removed'
    }
    # BeyondTrust bundled .NET libraries
    $bt = @(
        @("$env:ProgramFiles\BeyondTrust\Discovery\Client\Phoenix.Client.deps.json", 'MySqlConnector', '2.6.1', '2.5.0.0'),
        @("$env:ProgramFiles\BeyondTrust\Discovery\Service\Phoenix.Service.deps.json", 'MySqlConnector', '2.6.1', '2.5.0.0'),
        @("$env:ProgramFiles\BeyondTrust\Resource Broker\PasswordServices\Plugins\10D572A4-B52B-4CBE-BC6E-4976306CA5B3\PasswordSafe.PlatformPlugin.MySql.deps.json", 'MySqlConnector', '2.6.1', '2.3.7.0'),
        @("$env:ProgramFiles\BeyondTrust\Resource Broker\PasswordServices\Plugins\74CCE1EA-F1B2-4DA0-82B1-4FFBA866BD6E\PasswordSafe.PlatformPlugin.MongoDB.deps.json", 'Snappier', '1.3.1', '1.0.0.0'),
        @("$env:ProgramFiles\BeyondTrust\Resource Broker\PasswordServices\Plugins\74CCE1EA-F1B2-4DA0-82B1-4FFBA866BD6E\PasswordSafe.PlatformPlugin.MongoDB.deps.json", 'SharpCompress', '0.48.0', '0.30.1.0'))
    foreach ($b in $bt) {
        if (-not (Test-Path -LiteralPath $b[0])) { continue }
        $v = Get-DepsJsonVersion $b[0] $b[1]
        $st = if ($v -and (ConvertTo-Ver $v) -ge (ConvertTo-Ver $b[2])) { 'OK' } else { 'VENDOR' }
        Add-Sw '.NET libs' 'BeyondTrust (bundled)' "$($b[1]) in $(Split-Path $b[0] -Leaf)" $b[3] $(if ($v) { $v } else { 'Not found' }) ">= $($b[2]) (new BeyondTrust release)" $st $b[0]
    }
    # VC++ 2015-2022 redistributable
    foreach ($a in 'X64', 'X86') {
        $r = Read-RegValue "HKLM\SOFTWARE\Microsoft\VisualStudio\14.0\VC\Runtimes\$a" 'Version'
        if (-not $r) { $r = Read-RegValue "HKLM\SOFTWARE\WOW6432Node\Microsoft\VisualStudio\14.0\VC\Runtimes\$a" 'Version' }
        if ($r) {
            $st = if ((ConvertTo-Ver $r.Value) -ge (ConvertTo-Ver '14.40.33816')) { 'OK' } else { 'TO FIX' }
            Add-Sw 'QID 92183' 'VC++ redistributable' "VC++ 2015-2022 $a" $(if ($a -eq 'X64') { 'v14.26.28720.03' } else { '-' }) $r.Value '14.40.33816 or later (CVE-2024-43590)' $st ''
        }
    }
    # QID 105234: the accounts named in the report for this server, then any other unused local account
    # Optional file, one line per server:  SERVERNAME=account1,account2
    $named = @{}; if (Test-Path "$CR\named_accounts.txt") { Get-Content "$CR\named_accounts.txt" | Where-Object { $_ -match '^\s*([^=\s]+)\s*=\s*(.+)$' } | ForEach-Object { $named[$Matches[1]] = @($Matches[2] -split ',' | ForEach-Object { $_.Trim() }) } }
    $repAcc = @($named["$env:COMPUTERNAME"] | Where-Object { $_ })
    foreach ($a in $repAcc) {
        $u = Get-LocalUser | Where-Object { $_.Name -eq $a } | Select-Object -First 1
        if (-not $u) { $cur = 'Not a local account on this server'; $st = 'CHECK' }
        elseif ($u.Enabled) { $cur = "Enabled (last logon: $(if ($u.LastLogon) { $u.LastLogon.ToString('yyyy-MM-dd') } else { 'never' }))"; $st = 'DECISION' }
        else { $cur = 'Disabled'; $st = 'OK' }
        Add-Sw 'QID 105234' 'Local accounts' "Account $a (named in report)" 'Active, unused' $cur 'Removed, or disabled after owner confirms' $st $(if (-not $u) { 'Already removed, or it is a domain account' } else { '' })
    }
    $old = @(Get-LocalUser | Where-Object { $_.Enabled -and $repAcc -notcontains $_.Name -and $_.SID.Value -notmatch '-(500|501|503|504)$' -and (-not $_.LastLogon -or $_.LastLogon -lt (Get-Date).AddDays(-90)) })
    $st = if ($old) { 'DECISION' } else { 'OK' }
    Add-Sw 'QID 105234' 'Local accounts' 'Other enabled accounts not used for 90+ days' 'Not in report' $(if ($old) { ($old | ForEach-Object { "$($_.Name) (last: $(if ($_.LastLogon) { $_.LastLogon.ToString('yyyy-MM-dd') } else { 'never' }))" }) -join ', ' } else { 'None' }) 'Disable after owner confirms' $st ''
    $rows
}

# ---------------- output ----------------
function Write-CrInfo {
    $cs = Get-CimInstance Win32_ComputerSystem
    "Server      : $env:COMPUTERNAME   (" + $(if ($cs.PartOfDomain) { "DOMAIN $($cs.Domain)" } else { "WORKGROUP $($cs.Workgroup)" }) + ')'
    "Run as      : $([Security.Principal.WindowsIdentity]::GetCurrent().Name)"
    try { $g = (gpresult /r /scope:computer 2>$null) -join "`n"; if ($g -match '(?s)Applied Group Policy Objects\s*-+\s*(.*?)\r?\n\s*\r?\n') { "Domain GPOs : " + (($Matches[1] -split "`n" | ForEach-Object { $_.Trim() } | Where-Object { $_ }) -join ', ') } } catch {}
    try { $fw = Get-NetFirewallProfile -PolicyStore ActiveStore | ForEach-Object { "$($_.Name)=$(if ("$($_.Enabled)" -eq 'True') { 'ON' } else { 'OFF' })" }; "Firewall    : $($fw -join ', ')" } catch {}
    try { "Secure Boot : $(Confirm-SecureBootUEFI)" } catch { 'Secure Boot : not available' }
    $lat = Read-RegValue 'HKLM\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\System' 'LocalAccountTokenFilterPolicy'
    "Local admin remote access (LocalAccountTokenFilterPolicy): $(if ($lat) { $lat.Value } else { 'Not set' })"
    $pending = (Test-Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending') -or (Test-Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\WindowsUpdate\Auto Update\RebootRequired')
    "Reboot pending: $pending"
}
function Show-CrResult($comp, $sw, $tag) {
    $all = @()
    foreach ($x in $comp) { $all += [pscustomobject]@{ Server = $env:COMPUTERNAME; Category = $x.I.Cat; ID = $x.I.Id; Setting = $x.I.Title; Tier = $x.I.Tier; Reported = $x.I.Reported; Current = $x.Show; Expected = (Show-Expected $x.I); Status = $x.St; Note = $x.Note } }
    foreach ($x in $sw) { $all += [pscustomobject]@{ Server = $env:COMPUTERNAME; Category = "13 Software - $($x.Cat)"; ID = $x.Id; Setting = $x.Item; Tier = 'SW'; Reported = $x.Reported; Current = $x.Current; Expected = $x.Expected; Status = $x.St; Note = $x.Note } }
    $csv = "$CR\CR2768_$($env:COMPUTERNAME)_$($tag)_$(Get-Date -f yyyyMMdd_HHmmss).csv"
    $all | Export-Csv $csv -NoTypeInformation -Encoding UTF8
    ''
    ($all | Where-Object { $_.Status -ne 'OK' } | Sort-Object { [int](($_.Category -split ' ')[0]) }, ID | Format-Table Category, ID, Setting, Current, Expected, Status -AutoSize -Wrap | Out-String -Width 250).TrimEnd()
    ''
    'Summary by category (OK / TO FIX / DECISION / VENDOR):'
    ($all | Group-Object Category | Sort-Object { [int](($_.Name -split ' ')[0]) } | ForEach-Object {
        $g = $_.Group
        [pscustomobject]@{ Category = $_.Name; OK = @($g | Where-Object Status -eq 'OK').Count; 'TO FIX' = @($g | Where-Object Status -eq 'TO FIX').Count; DECISION = @($g | Where-Object Status -eq 'DECISION').Count; VENDOR = @($g | Where-Object Status -in 'VENDOR', 'CHECK').Count }
    } | Format-Table -AutoSize | Out-String).TrimEnd()
    "TOTAL  OK: $(@($all | Where-Object Status -eq 'OK').Count)   TO FIX: $(@($all | Where-Object Status -eq 'TO FIX').Count)   DECISION: $(@($all | Where-Object Status -eq 'DECISION').Count)   VENDOR: $(@($all | Where-Object Status -in 'VENDOR', 'CHECK').Count)"
    "Full list saved: $csv"
}
function Assert-Admin {
    if (-not ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) { throw 'Open Windows PowerShell as Administrator, then run this again.' }
}
function Confirm-Snapshot {
    $a = Read-Host "Did you take a GCP disk snapshot of $env:COMPUTERNAME? Type YES to continue"
    if ($a -ne 'YES') { throw 'Stopped. Take the GCP snapshot first. Nothing was changed.' }
}

# ---------------- commands ----------------
function Test-CR {
    Assert-Admin
    Write-CrInfo
    Show-CrResult @(Get-ComplianceState) @(Get-SoftwareState) 'Check'
}

function Set-CR {
    Assert-Admin
    Confirm-Snapshot
    Write-CrInfo
    $state = @(Get-ComplianceState)
    $first = "$CR\before_first.json"
    $backup = @($state | ForEach-Object {
        $c = $_.Cur
        if ($_.I.Kind -eq 'REG') { $r = Read-RegValue $_.I.Path $_.I.Name; $c = if ($r) { @{ Value = $r.Value; Kind = $r.Kind } } else { $null } }
        [pscustomobject]@{ Id = $_.I.Id; Kind = $_.I.Kind; Cur = $c }
    })
    $json = $backup | ConvertTo-Json -Depth 6
    $json | Set-Content "$CR\before_$(Get-Date -f yyyyMMdd_HHmmss).json"
    if (-not (Test-Path $first)) { $json | Set-Content $first; "Old values saved: $first" } else { "Original values were saved on the first run: $first (kept)" }
    $access = @{}; $rights = @{}; $done = 0; $fail = 0
    foreach ($x in $state | Where-Object { $_.St -eq 'TO FIX' }) {
        $i = $x.I
        try {
            switch ($i.Kind) {
                'REG'  { Write-RegValue $i.Path $i.Name $i.Type $i.Set }
                'SEC'  { $access[$i.Path] = $i.Set }
                'URA'  { $rights[$i.Path] = $i.Set }
                'DENY' { $rights[$i.Path] = ((@("$($x.Cur)" -split ',' | Where-Object { $_ }) + @($i.Set -split ',')) | Select-Object -Unique) -join ',' }
                'AUD'  { Set-AuditBits $i.Path ([int]$x.Cur -bor [int]$i.Set) }
                'NAME' { $u = Get-LocalUser | Where-Object { $_.SID.Value -like "*-$($i.Path)" } | Select-Object -First 1; if ($i.Path -eq '501') { Rename-LocalUser -SID $u.SID -NewName 'GuestDisabled' } }
                'USR'  { foreach ($pr in Get-Profiles) { Invoke-InHive $pr { param($root) Write-RegValue "$root\$($i.Path)" $i.Name $i.Type $i.Set } | Out-Null } }
            }
            $done++
        } catch { $fail++; "FAILED $($i.Id) $($i.Title): $($_.Exception.Message)" }
    }
    if ($access.Count -or $rights.Count) { try { Set-SecPol $access $rights } catch { $fail++; "FAILED password policy / user rights: $($_.Exception.Message)" } }
    "Changed: $done settings. Failed: $fail. Tier C items were NOT changed."
    'A reboot is recommended (some network/LSA settings take effect after restart). Then test the application and run Test-CR again.'
    Show-CrResult @(Get-ComplianceState) @() 'AfterSet'
}

function Undo-CR {
    Assert-Admin
    $first = "$CR\before_first.json"
    if (-not (Test-Path $first)) { throw "No saved values ($first). Nothing to undo." }
    $old = @{}; foreach ($o in (Get-Content $first -Raw | ConvertFrom-Json)) { $old[$o.Id] = $o }
    $state = @(Get-ComplianceState)
    $access = @{}; $rights = @{}
    foreach ($x in $state) {
        $i = $x.I; $o = $old[$i.Id]; if (-not $o) { continue }
        try {
            switch ($i.Kind) {
                'REG'  { if ($null -eq $o.Cur) { Remove-RegValue $i.Path $i.Name } else { $k = if ($o.Cur.Kind -in 'String', 'ExpandString', 'DWord') { $o.Cur.Kind } else { $i.Type }; Write-RegValue $i.Path $i.Name $k $o.Cur.Value } }
                'SEC'  { if ($o.Cur) { $access[$i.Path] = $o.Cur } }
                'URA'  { $rights[$i.Path] = "$($o.Cur)" }
                'DENY' { $rights[$i.Path] = "$($o.Cur)" }
                'AUD'  { Set-AuditBits $i.Path ([int]$o.Cur) }
                'NAME' { if ($o.Cur -and $x.Cur -ne $o.Cur) { $u = Get-LocalUser | Where-Object { $_.SID.Value -like "*-$($i.Path)" } | Select-Object -First 1; Rename-LocalUser -SID $u.SID -NewName $o.Cur } }
                'USR'  {
                    $vals = @{}; foreach ($v in @($o.Cur)) { if ($v) { $vals[$v.Sid] = $v.Value } }
                    foreach ($pr in Get-Profiles) { $ov = $vals[$pr.Sid]; Invoke-InHive $pr { param($root) if ($null -eq $ov) { Remove-RegValue "$root\$($i.Path)" $i.Name } else { Write-RegValue "$root\$($i.Path)" $i.Name $i.Type $ov } } | Out-Null }
                }
            }
        } catch { "FAILED undo $($i.Id): $($_.Exception.Message)" }
    }
    Set-SecPol $access $rights
    Rename-Item $first "before_first_undone_$(Get-Date -f yyyyMMdd_HHmmss).json"
    'Old values restored. Reboot recommended.'
}

function Get-CrFile($url, $name) {
    $out = Join-Path $CR $name
    Invoke-WebRequest -Uri $url -OutFile $out -UseBasicParsing
    $out
}
function Assert-MsSigned($file) {
    $s = Get-AuthenticodeSignature -FilePath $file
    if ($s.Status -ne 'Valid' -or $s.SignerCertificate.Subject -notmatch 'O=Microsoft Corporation') { throw "$file is not signed by Microsoft ($($s.Status)). Not installed." }
}
function Invoke-CrInstaller($file, $arguments) {
    $p = Start-Process -FilePath $file -ArgumentList $arguments -Wait -PassThru
    if ($p.ExitCode -notin 0, 3010, 1641) { throw "$(Split-Path $file -Leaf) exit code $($p.ExitCode)" }
    if ($p.ExitCode -in 3010, 1641) { $script:NeedReboot = $true }
}

function Update-CR {
    Assert-Admin
    Confirm-Snapshot
    $script:NeedReboot = $false
    $log = "$CR\Update_$(Get-Date -f yyyyMMdd_HHmmss).log"
    function Step($name, [scriptblock]$sb) { "`n== $name"; try { & $sb 2>&1 | Tee-Object -FilePath $log -Append | Out-String | Write-Host; "   done" } catch { "   FAILED: $($_.Exception.Message)" | Tee-Object -FilePath $log -Append } }

    Step 'Google guest environment, OS Config, Ops Agent (googet update)' {
        $g = "$env:ProgramData\GooGet\googet.exe"
        if (-not (Test-Path $g)) { 'googet not installed - skipped'; return }
        & $g -noconfirm update
    }
    Step 'Google Cloud SDK (gcloud components update)' {
        $gc = "${env:ProgramFiles(x86)}\Google\Cloud SDK\google-cloud-sdk\bin\gcloud.cmd"
        if (-not (Test-Path $gc)) { 'Cloud SDK not installed - skipped'; return }
        & $gc components update --quiet
    }
    Step 'Azure Arc agent (latest from Microsoft)' {
        if (-not (Test-Path "$env:ProgramFiles\AzureConnectedMachineAgent\azcmagent.exe")) { 'Arc agent not installed - skipped'; return }
        $f = Get-CrFile 'https://aka.ms/AzureConnectedMachineAgent' 'AzureConnectedMachineAgent.msi'
        Assert-MsSigned $f
        Invoke-CrInstaller 'msiexec.exe' "/i `"$f`" /qn /norestart /l*v `"$CR\arc_install.log`""
        & "$env:ProgramFiles\AzureConnectedMachineAgent\azcmagent.exe" version
    }
    Step 'PowerShell 7 -> latest 7.6 LTS' {
        $pw = "$env:ProgramFiles\PowerShell\7\pwsh.exe"
        if (-not (Test-Path $pw)) { 'PowerShell 7 not installed - skipped'; return }
        $rel = Invoke-RestMethod 'https://api.github.com/repos/PowerShell/PowerShell/releases?per_page=40' -UseBasicParsing
        $r = $rel | Where-Object { $_.tag_name -match '^v7\.6\.\d+$' -and -not $_.prerelease } | Sort-Object { ConvertTo-Ver $_.tag_name } -Descending | Select-Object -First 1
        $v = $r.tag_name.TrimStart('v')
        if ((ConvertTo-Ver (Get-Item $pw).VersionInfo.ProductVersion) -ge (ConvertTo-Ver $v)) { "Already $v"; return }
        $a = $r.assets | Where-Object { $_.name -eq "PowerShell-$v-win-x64.msi" }
        $f = Get-CrFile $a.browser_download_url $a.name
        if ($a.digest -match '^sha256:(\w+)$' -and (Get-FileHash $f -Algorithm SHA256).Hash -ne $Matches[1].ToUpper()) { throw 'PowerShell MSI hash does not match GitHub. Not installed.' }
        Assert-MsSigned $f
        Invoke-CrInstaller 'msiexec.exe' "/i `"$f`" /qn /norestart /l*v `"$CR\pwsh_install.log`""
        "pwsh.exe now: $((Get-Item $pw).VersionInfo.ProductVersion)"
    }
    Step 'Microsoft Edge -> latest Stable' {
        $ed = "${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe"
        if (-not (Test-Path $ed)) { 'Edge not installed - skipped'; return }
        $p = (Invoke-RestMethod 'https://edgeupdates.microsoft.com/api/products' -UseBasicParsing) | Where-Object { $_.Product -eq 'Stable' }
        $r = $p.Releases | Where-Object { $_.Platform -eq 'Windows' -and $_.Architecture -eq 'x64' } | Sort-Object { ConvertTo-Ver $_.ProductVersion } -Descending | Select-Object -First 1
        if ((ConvertTo-Ver (Get-Item $ed).VersionInfo.ProductVersion) -ge (ConvertTo-Ver $r.ProductVersion)) { "Already $($r.ProductVersion)"; return }
        $a = $r.Artifacts | Where-Object { $_.ArtifactName -eq 'msi' } | Select-Object -First 1
        $f = Get-CrFile $a.Location "MicrosoftEdgeEnterpriseX64_$($r.ProductVersion).msi"
        if ((Get-FileHash $f -Algorithm $a.HashAlgorithm).Hash -ne $a.Hash) { throw 'Edge MSI hash does not match Microsoft. Not installed.' }
        Assert-MsSigned $f
        Invoke-CrInstaller 'msiexec.exe' "/i `"$f`" /qn /norestart /l*v `"$CR\edge_install.log`""
        "msedge.exe now: $((Get-Item $ed).VersionInfo.ProductVersion)"
    }
    Step 'Visual C++ 2015-2022 redistributable -> latest' {
        $any = $false
        foreach ($a in 'X64', 'X86') {
            $r = Read-RegValue "HKLM\SOFTWARE\Microsoft\VisualStudio\14.0\VC\Runtimes\$a" 'Version'
            if (-not $r) { $r = Read-RegValue "HKLM\SOFTWARE\WOW6432Node\Microsoft\VisualStudio\14.0\VC\Runtimes\$a" 'Version' }
            if (-not $r -or (ConvertTo-Ver $r.Value) -ge (ConvertTo-Ver '14.40.33816')) { continue }
            $any = $true
            $f = Get-CrFile "https://aka.ms/vs/17/release/vc_redist.$($a.ToLower()).exe" "vc_redist.$($a.ToLower()).exe"
            Assert-MsSigned $f
            Invoke-CrInstaller $f "/install /quiet /norestart /log `"$CR\vcredist_$a.log`""
            "VC++ $a now: $((Read-RegValue "HKLM\SOFTWARE\Microsoft\VisualStudio\14.0\VC\Runtimes\$a" 'Version').Value)"
        }
        if (-not $any) { 'Not installed or already current - skipped' }
    }
    Step '.NET 8 runtime -> 8.0.34 (last .NET 8 patch)' {
        $have = @(foreach ($root in @("$env:ProgramFiles\dotnet\shared", "${env:ProgramFiles(x86)}\dotnet\shared")) { Get-ChildItem "$root\*\8.*" -Directory -ErrorAction SilentlyContinue })
        $low = @($have | Where-Object { (ConvertTo-Ver $_.Name) -lt (ConvertTo-Ver '8.0.34') })
        if (-not $low) { 'No old .NET 8 runtime - skipped'; return }
        $rel = Invoke-RestMethod 'https://dotnetcli.blob.core.windows.net/dotnet/release-metadata/8.0/releases.json' -UseBasicParsing
        $r = $rel.releases | Where-Object { $_.'release-version' -eq $rel.'latest-release' } | Select-Object -First 1
        $files = @($r.'aspnetcore-runtime'.files | Where-Object { $_.name -eq 'dotnet-hosting-win.exe' })
        if ($have | Where-Object { $_.FullName -like '*WindowsDesktop.App*' -and $_.FullName -notlike '*(x86)*' }) { $files += $r.windowsdesktop.files | Where-Object { $_.name -eq 'windowsdesktop-runtime-win-x64.exe' } }
        if ($have | Where-Object { $_.FullName -like '*WindowsDesktop.App*' -and $_.FullName -like '*(x86)*' }) { $files += $r.windowsdesktop.files | Where-Object { $_.name -eq 'windowsdesktop-runtime-win-x86.exe' } }
        foreach ($x in $files) {
            $f = Get-CrFile $x.url (Split-Path $x.url -Leaf)
            if ((Get-FileHash $f -Algorithm SHA512).Hash -ne $x.hash.ToUpper()) { throw "$($x.name) hash does not match Microsoft. Not installed." }
            Assert-MsSigned $f
            Invoke-CrInstaller $f "/install /quiet /norestart /log `"$CR\$($x.name).log`""
        }
        'Installed .NET 8 folders now: ' + ((@(foreach ($root in @("$env:ProgramFiles\dotnet\shared", "${env:ProgramFiles(x86)}\dotnet\shared")) { Get-ChildItem "$root\*\8.*" -Directory -ErrorAction SilentlyContinue | ForEach-Object { "$($_.Parent.Name) $($_.Name)" } })) -join ', ')
    }
    Set-Content "$CR\updated.flag" (Get-Date -f s)
    "`nLog: $log"
    if ($script:NeedReboot) { 'REBOOT REQUIRED by an installer. Reboot, then run Test-CR.' } else { 'Reboot recommended (services pick up the new files), then run Test-CR.' }
    Show-CrResult @() @(Get-SoftwareState) 'AfterUpdate'
}

'CHG0002768 commands loaded. Nothing has been changed.  Next: Test-CR'

