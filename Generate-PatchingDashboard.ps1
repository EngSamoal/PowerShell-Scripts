<#
.SYNOPSIS
    Generates a professional, self-contained HTML executive dashboard for a
    monthly Windows Server patching activity, using an Excel workbook as the
    ONLY source of truth.

.DESCRIPTION
    The workflow is:  Excel sheet  ->  this script  ->  Executive dashboard.

    The script never asks you to type the Site Name, Engineer / Implementer,
    server counts, statuses, dates or any other reporting figure. Every value
    is read and calculated directly from the workbook.

        * Site column            -> ignored: one report for the whole workbook
        * Engineer / Implementer -> read from the "Update Engineer" column
        * Patching month / date  -> derived from the "Start Patching Date" column
        * Server list, OS, owners -> read row by row
        * All KPIs and %          -> calculated dynamically

    The original workbook is opened READ-ONLY (via the ImportExcel module) and
    is never modified. If the file is locked (open in Excel) the script
    transparently works on a temporary copy.

.PARAMETER InputExcel
    Mandatory. Full path to the monthly patching workbook (.xlsx / .xlsm).

.PARAMETER OutputFolder
    Optional. Folder for the generated report(s) and log file.
    Default: a "PatchingReports" sub-folder next to the Excel file.

.PARAMETER WorksheetName
    Optional. Force a specific worksheet. If omitted the script auto-selects the
    sheet that actually contains the patching data (HostName + Status columns).

.PARAMETER HeaderRow
    Optional. Row number that holds the column headers. Default: 1.

.PARAMETER SiteName
    Optional OVERRIDE only. Use it if the workbook has no Site column at all.
    Never required for normal runs.

.PARAMETER EngineerName
    Optional OVERRIDE only. Same idea as -SiteName.

.PARAMETER PatchingMonth
    Optional OVERRIDE only, e.g. "September 2026". Normally derived from the dates.

.PARAMETER ComplianceThreshold
    Completion %% at or above which the site is considered "On Track". This only
    drives the wording of the "Overall Status" card - no compliance figure or
    gauge is shown on this per-site dashboard (that belongs in the separate
    consolidated dashboard). Default: 95.

.PARAMETER ColumnMapPath
    Optional path to a JSON file that adds/overrides the column-name aliases,
    e.g.  { "HostName": ["Node","CI Name"], "Status": ["Patch State"] }

.PARAMETER CombineSites
    If the workbook contains more than one site, produce ONE combined dashboard
    titled "MULTIPLE SITES" instead of one dashboard per site (the default).

.PARAMETER ExportPdf
    Also produce a PDF next to the HTML (uses headless Microsoft Edge or Chrome
    if available; best effort).

.PARAMETER OverallSummary
    Answers the start-up question "Is it the last day of the patching activity?"
    in advance (use -OverallSummary:$false for No). Yes = the report ends with an
    "Overall Summary"; No = the running "Cumulative Summary". If you leave it out,
    the script asks you when it starts.

.PARAMETER LeftLogo
    Optional image file (png/jpg/svg) for the top-left corner. Default: built-in SAMI logo.

.PARAMETER RightLogo
    Optional image file (png/jpg/svg) for the top-right corner. Default: built-in Qiddiya logo.

.PARAMETER Open
    Open each generated HTML report when finished.

.EXAMPLE
    .\Generate-PatchingDashboard.ps1 -InputExcel "C:\Reports\September-Patching.xlsx"

.EXAMPLE
    .\Generate-PatchingDashboard.ps1 -InputExcel "C:\Patching\September.xlsx" -OutputFolder "C:\Patching\Reports" -ExportPdf

.NOTES
    Requires PowerShell 5.1+ and the ImportExcel module (no Microsoft Excel /
    COM needed).
        Install-Module ImportExcel -Scope CurrentUser
#>

#Requires -Version 5.1
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true, Position = 0)]
    [ValidateNotNullOrEmpty()]
    [string]$InputExcel,

    [string]$OutputFolder,

    [string]$WorksheetName,

    [ValidateRange(1, 100)]
    [int]$HeaderRow = 1,

    [string]$SiteName,        # optional override only
    [string]$EngineerName,    # optional override only
    [string]$PatchingMonth,   # optional override only  (e.g. "September 2026")
    [string]$CRNumber,        # optional: change request number shown under the title
    [string]$CRDescription,   # optional: short description shown next to CRNumber
    [string]$CR2Number,       # optional: second change request worked on in the same activity
    [string]$CR2Description,  # optional: short description shown next to CR2Number

    [ValidateRange(0, 100)]
    [double]$ComplianceThreshold = 95.0,

    [string]$ColumnMapPath,

    [switch]$CombineSites,
    [switch]$ExportPdf,
    [switch]$OverallSummary,   # last day: Overall Summary replaces the Cumulative Summary (asked at start if omitted)
    [string]$LeftLogo,         # optional override of the built-in top-left logo
    [string]$RightLogo,        # optional override of the built-in top-right logo
    [switch]$Open
)

$ScriptBuild = '2026-12-17.1'

# Every date in the report uses this format (e.g. 15-Dec-2026), in English whatever the PC's language.
$DateFormat = 'dd-MMM-yyyy'
$EnCulture  = [System.Globalization.CultureInfo]::InvariantCulture   # printed in the log + report footer so you can confirm which copy ran
$ErrorActionPreference = 'Stop'
$script:LogFile = $null
$script:ExitCode = 0

# ======================================================================
# 1. COLUMN NAME ALIASES  --  adjust here if your headers differ
# ----------------------------------------------------------------------
# Canonical field  =  list of header names that may appear in the sheet.
# Matching is case-insensitive and ignores spaces / punctuation, and also
# matches when the real header simply STARTS WITH the alias (handy for
# long headers such as "OS(Provide Image) || VA(Provide OVA)").
# ======================================================================
$ColumnAliases = [ordered]@{
    SiteName       = @()   # the Site column is ignored on purpose: one report for the whole workbook
    BusinessOwner  = @('Business Owner', 'Business Owners', 'App Owner', 'Application Owner', 'Service Owner', 'Product Owner')
    TechnicalOwner = @('Technical Owner', 'Tech Owner', 'System Owner', 'Server Owner', 'Infra Owner', 'Administrator', 'Admin', 'Support Owner')
    HostName       = @('VM NAME', 'VM Name', 'VMName', 'VM', 'HostName', 'Host Name', 'Host', 'Server Name', 'Server', 'Servername', 'Computer Name', 'ComputerName', 'Machine', 'Node', 'CI Name', 'Device')
    IPAddress      = @('IP Address', 'IPAddress', 'IP', 'IP Addr', 'Address', 'Mgmt IP', 'Management IP', 'Primary IP')
    OS             = @('OS', 'Operating System', 'OS Name', 'OS Version', 'Platform', 'Image', 'OS(Provide Image)', 'OS (Provide Image)')
    Engineer       = @('Update Engineer', 'Engineer', 'Implementer', 'Implemented By', 'Patching Engineer', 'Patch Engineer', 'Performed By', 'Executed By', 'Assigned To', 'Owner Engineer', 'Resource', 'Applied By')
    CompletedDate  = @('Completed Date', 'Completed Day', 'Completion Date', 'Completion Day', 'Date Completed', 'Day Completed', 'Completed On', 'Completed', 'Patched Date', 'Patched Day', 'Patched On', 'Patch Completed Date', 'Patching Completed Date', 'Patching Completion Date', 'Completed Date / Justification', 'Completed Date or Justification')
    StartDate      = @('Patching starting Date', 'Patching Starting Date', 'Start Patching Date', 'Patching Start Date', 'Patching Date', 'Patch Date', 'Start Date', 'Scheduled Date', 'Activity Date', 'Maintenance Date', 'Date')
    Status         = @('Patching Status', 'Patch Status', 'Status', 'Result', 'Outcome', 'State', 'Compliance Status', 'Patch State', 'Activity Status')
    Notes          = @('Notes', 'Note')
    Remarks        = @('Issues in the source excel sheet', 'Issue', 'Issues', 'Remarks', 'Remark', 'Comments', 'Comment', 'Reason', 'Root Cause', 'RootCause', 'Failure Reason', 'FailureReason', 'Error', 'Error Details', 'Details', 'Description', 'Observation', 'Findings', 'Justification')
    Excluded       = @('Excluded', 'Exclude', 'Exclusion', 'Excluded by Management', 'Management Decision', 'Descoped', 'Out of Scope', 'Exempted', 'Exception')
}

# Fields that MUST be present for the script to run.
$RequiredFields = @('HostName', 'Status')

# ======================================================================
# 1b. SITE CODE -> FULL SITE NAME  --  add / edit your codes here
# ----------------------------------------------------------------------
# If the workbook (Site column) or the Excel file name contains a short
# code, it is expanded to the full site name for the dashboard header.
# Matching is case-insensitive; the code may appear on its own ("SF") or
# as a separate token ("SF - Prod", "Site: SF", "SixFlags(SF)").
# Unknown values are used exactly as they appear in the sheet.
# ======================================================================
$SiteNameMap = @{
    'SF'  = 'Six Flags'
    'AQ'  = 'Aquarabia'
    'AQA' = 'Aquarabia'
    'AMC' = 'AMC'
    'TB'  = 'SEVEN Tabuk'
    'AB'  = 'SEVEN Abha'
    'HA'  = 'SEVEN Alhamra'
}

# Built-in corner logos (PNG, base64). Replace with -LeftLogo / -RightLogo if needed.
$DefaultLeftLogo  = 'data:image/png;base64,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u8IEfcXwCodMYNgIMhRQAGG7qFnKkXT6iTfNTPW0u5fcWfOEEJqSD+Xk5JSnpKSs51tkO+jJv+Gay19olOoNuq0YuaCPcSCsq6AspFvkZl8jvAN4BWjtKLljUSoq2Jg+6dtJQz2pnsO2FL0dCAS9GDoX+JrguTVsMqErLsDkfLLIrA3Ic6E+P3y3VrqiotL5qYst6tutUeiWyk5Lm9f10EO/veLCUa809nhiaZjXJxx5+MRjOx/+cVp5+ToyzT3+86Q4doi6IBcXxtINmCxrBssUY21WwQU/DptcDj1kzXToQ5wmRj4VxDwNk4xF7TBRdHsCPYYozY7Eupiw1SYFoTtBlI3Aj8KPARZgk8emKij4CWiENbltRV7U78XYelSIPKgyxQNj2jil0ev33XjDv+654aonH7j52qc3YfTVTz8wGnEHHL4K8QQ4znnsV0+rLZxI2x/8azb3n2Vx03VP3X7FHx48b8hpt6Qq1za3QtIdaRPU60Z/Mf3NNMuIkMAqyOCvpt48rJymcAPi143plC5XBZqlH/52OOSSUPZqVJvpD/aQJyuYcvRhHT+9/5brnv3zndc/N+a2a56+/+arnrrvpmuevO/Gqxzce8MVTybwwE1XPv3grVc/ty08dPv1z/8JePjGa/7xwDV/ePTua6566vB2rd8IhSyYzZrStoIpy+655bZX778Z+nATdHwbePDmq599aPTVzz108zYw+pp/PnLnzS89cPtNz1976aVvHdah9fqaNe3+mNZa4FiqkbDCiwf16fX9Scd0/bZZqven+0ff8L90j5gVSk3NrohENu7+ltSsIQajd99NVz/54Ohr/vHg6Guf+9Ot1z730O3XOHjwNozjVrhm89g6eYjDv/emq5647uLz7hxz2w3/ve26y19sIkSgZk01Y5hvxX6P69OH77z9g3tuuPZv11547ugHbrrmmYdvvfG/Y2657j9jbrl2O+D86/7zEGgeufOGVx+I6+Hf77jm6scuv/DC12SXTp3yRw4+6brzTxl427mD+o/eefRF2erYFV77QtkBo88ZPOCWswb1++cxbTssUCWhbSqckoG20xd83qFULSMlLSJtksRKVPI0FYr4B88NjKlP5dDpva7JP7xV778b2vguzedbheSkq0UCdoUdzfD7l3Zu3fSJnv173z1yYN/R55zS/5ZzTz3ptnNPha5ugbMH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'
$DefaultRightLogo = 'data:image/png;base64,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'

# Text shown directly under the report title.  -EngineerName overrides it.
$ImplementedBy = 'Asset IT Operations'

# ======================================================================
# 2. STATUS NORMALISATION  --  adjust the keyword lists if needed
# ----------------------------------------------------------------------
# Every raw status is lower-cased and stripped of non-alphanumerics, then
# tested (as a substring) against these lists, in this priority order:
#   negative-completed  ->  Pending
#   Failed keywords     ->  Failed
#   Completed keywords  ->  Completed
#   Pending keywords    ->  Pending
#   anything else / blank ->  Unknown   (NEVER counted as completed)
# ======================================================================
$StatusKeywords = @{
    Failed    = @('failed', 'fail', 'failure', 'error', 'errored', 'unsuccessful', 'aborted', 'rollback', 'rolledback', 'cancelled', 'canceled')
    Excluded  = @('exclu', 'execlu', 'exculd', 'exlud', 'excld', 'exempt', 'descope', 'outofscope', 'notinscope', 'removedfromscope', 'waived', 'waiver', 'permanagement', 'managementexclusion')
    Completed = @('completed', 'complete', 'done', 'success', 'successful', 'successfullypatched', 'patchedsuccessfully', 'patched', 'patchingcompleted', 'installed', 'applied', 'closed', 'resolved', 'compliant', 'uptodate', 'fullypatched', 'ok', 'pass', 'passed', 'green')
    Pending   = @('pending', 'notstarted', 'yettostart', 'tobestarted', 'tobedone', 'scheduled', 'planned', 'inprogress', 'wip', 'workinprogress', 'ongoing', 'incomplete', 'partiallycompleted', 'partial', 'onhold', 'hold', 'deferred', 'postponed', 'rescheduled', 'skipped', 'queued', 'inqueue', 'open', 'new', 'rebootpending', 'pendingreboot', 'amber', 'yellow')
}

# ======================================================================
# 3. PALETTE
# ======================================================================
$Palette = @{
    Green   = '#1F8A4C'
    Amber   = '#C77700'
    Red     = '#C0392B'
    Grey    = '#6B7683'
    Ink     = '#1F2933'
    Line    = '#E3E8EF'
    SlateHi = '#1D4E79'
    SlateLo = '#0F2A43'
    Bg      = '#F4F6F9'
}

# ======================================================================
#  HELPER FUNCTIONS
# ======================================================================
function Write-Log {
    param(
        [Parameter(Mandatory)] [string]$Message,
        [ValidateSet('INFO', 'OK', 'WARN', 'ERROR')] [string]$Level = 'INFO'
    )
    $ts   = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
    $line = '[{0}] [{1,-5}] {2}' -f $ts, $Level, $Message
    switch ($Level) {
        'ERROR' { Write-Host $line -ForegroundColor Red }
        'WARN'  { Write-Host $line -ForegroundColor Yellow }
        'OK'    { Write-Host $line -ForegroundColor Green }
        default { Write-Host $line -ForegroundColor Gray }
    }
    if ($script:LogFile) {
        try { Add-Content -LiteralPath $script:LogFile -Value $line -Encoding UTF8 } catch { }
    }
}

function Get-Prop {
    # Safe property read from a PSCustomObject row.
    param($Row, [string]$Name)
    if ([string]::IsNullOrEmpty($Name)) { return $null }
    $p = $Row.PSObject.Properties[$Name]
    if ($p) { return $p.Value }
    return $null
}

function ConvertTo-Text {
    param($Value)
    if ($null -eq $Value) { return '' }
    return ([string]$Value).Trim()
}

function ConvertTo-HtmlSafe {
    param([string]$Text)
    if ([string]::IsNullOrEmpty($Text)) { return '' }
    return $Text.Replace('&', '&amp;').Replace('<', '&lt;').Replace('>', '&gt;').Replace('"', '&quot;').Replace("'", '&#39;')
}

function Get-NormalKey {
    param([string]$Text)
    if ($null -eq $Text) { return '' }
    return ($Text.ToLowerInvariant() -replace '[^a-z0-9]', '')
}

function ConvertTo-DateOrNull {
    param($Value)
    if ($null -eq $Value) { return $null }
    if ($Value -is [datetime]) { return [datetime]$Value }
    $s = ([string]$Value).Trim()
    if ($s -eq '') { return $null }

    # OADate serial number (Excel stores dates as numbers)
    $num = 0.0
    if ([double]::TryParse($s, [ref]$num) -and $num -gt 30000 -and $num -lt 80000) {
        try { return [datetime]::FromOADate($num) } catch { }
    }

    $formats = @(
        'yyyy-MM-dd', 'dd/MM/yyyy', 'MM/dd/yyyy', 'd/M/yyyy', 'M/d/yyyy',
        'dd-MM-yyyy', 'MM-dd-yyyy', 'dd.MM.yyyy', 'yyyy/MM/dd',
        'dd MMM yyyy', 'dd MMMM yyyy', 'MMM dd, yyyy', 'MMMM dd, yyyy',
        'dd-MMM-yyyy', 'dd-MMM-yy', 'yyyy-MM-dd HH:mm:ss'
    )
    foreach ($f in $formats) {
        try {
            return [datetime]::ParseExact($s, $f, [System.Globalization.CultureInfo]::InvariantCulture)
        } catch { }
    }
    $d = [datetime]::MinValue
    if ([datetime]::TryParse($s, [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::None, [ref]$d)) { return $d }
    if ([datetime]::TryParse($s, [System.Globalization.CultureInfo]::CurrentCulture,  [System.Globalization.DateTimeStyles]::None, [ref]$d)) { return $d }
    return $null
}

function Get-StatusBucket {
    param([string]$Raw)
    $n = Get-NormalKey $Raw
    if ($n -eq '') { return 'Unknown' }
    foreach ($kw in $StatusKeywords.Excluded)  { if ($n.Contains($kw)) { return 'Excluded' } }
    if ($n -match 'not(completed|complete|done|patched|installed|applied|started|successful)') { return 'Pending' }
    foreach ($kw in $StatusKeywords.Failed)    { if ($n.Contains($kw)) { return 'Failed' } }
    foreach ($kw in $StatusKeywords.Completed) { if ($n.Contains($kw)) { return 'Completed' } }
    foreach ($kw in $StatusKeywords.Pending)   { if ($n.Contains($kw)) { return 'Pending' } }
    return 'Unknown'
}

function Resolve-Columns {
    <#
        Maps every canonical field to the real header found in the sheet.
        Returns a hashtable  canonical -> actual header (or $null).
    #>
    param(
        [string[]]$PropertyNames,
        [System.Collections.Specialized.OrderedDictionary]$Aliases
    )
    $lookup = @{}
    foreach ($p in $PropertyNames) {
        $k = Get-NormalKey $p
        if ($k -and -not $lookup.ContainsKey($k)) { $lookup[$k] = $p }
    }
    $result  = @{}
    $claimed = @{}   # a real header can only be assigned to ONE canonical field
    foreach ($field in $Aliases.Keys) {
        $match = $null
        # 1. exact (normalised) match
        foreach ($alias in $Aliases[$field]) {
            $ak = Get-NormalKey $alias
            if ($ak -eq '') { continue }
            if ($lookup.ContainsKey($ak) -and -not $claimed.ContainsKey($lookup[$ak])) { $match = $lookup[$ak]; break }
        }
        # 2. starts-with / contains fallback (contains needs a >=5 char alias so
        #    short generic words like "date" cannot match "update", etc.)
        if (-not $match) {
            foreach ($alias in $Aliases[$field]) {
                $ak = Get-NormalKey $alias
                if ($ak.Length -lt 3) { continue }
                foreach ($k in $lookup.Keys) {
                    if ($claimed.ContainsKey($lookup[$k])) { continue }
                    if ($k -eq $ak -or $k.StartsWith($ak) -or ($ak.Length -ge 5 -and $k.Contains($ak))) { $match = $lookup[$k]; break }
                }
                if ($match) { break }
            }
        }
        if ($match) { $claimed[$match] = $true }
        $result[$field] = $match
    }
    return $result
}

function New-Slug {
    param([string]$Text, [string]$Fallback = 'Report')
    if ([string]::IsNullOrWhiteSpace($Text)) { $Text = $Fallback }
    $parts = ($Text -replace '[^A-Za-z0-9]+', ' ').Trim() -split '\s+'
    $tc = [System.Globalization.CultureInfo]::InvariantCulture.TextInfo
    $parts = $parts | Where-Object { $_ -ne '' } | ForEach-Object {
        if ($_ -cmatch '^[A-Z0-9]+$') { $_ } else { $tc.ToTitleCase($_.ToLowerInvariant()) }
    }
    if (-not $parts) { return $Fallback }
    return ($parts -join '-')
}

function Resolve-SiteName {
    # Expand a short site code (SF, AQ, AMC, TB, AB, HA ...) to its full name
    # using $SiteNameMap. Falls back to the original text when nothing matches.
    param([string]$Raw)
    $r = ([string]$Raw).Trim()
    if ($r -eq '') { return $r }
    if ($SiteNameMap.ContainsKey($r.ToUpperInvariant())) { return $SiteNameMap[$r.ToUpperInvariant()] }
    foreach ($tok in ($r -split '[^A-Za-z0-9]+')) {
        if ($tok -and $SiteNameMap.ContainsKey($tok.ToUpperInvariant())) { return $SiteNameMap[$tok.ToUpperInvariant()] }
    }
    return $r
}

function Get-MonthLabel {
    <# Most common month/year across a set of dates -> "September 2026" #>
    param([datetime[]]$Dates)
    $valid = @($Dates | Where-Object { $_ -is [datetime] -and $_ -ne [datetime]::MinValue })
    if ($valid.Count -eq 0) { return $null }
    $grp = $valid | Group-Object { '{0:0000}-{1:00}' -f $_.Year, $_.Month } |
        Sort-Object Count, Name -Descending | Select-Object -First 1
    $y, $m = $grp.Name -split '-'
    $name = [System.Globalization.CultureInfo]::CurrentCulture.DateTimeFormat.GetMonthName([int]$m)
    return ('{0} {1}' -f $name, $y)
}

function Get-MonthLabelFromString {
    param([string]$Text)
    if ([string]::IsNullOrWhiteSpace($Text)) { return $null }
    $months = 'January|February|March|April|May|June|July|August|September|October|November|December'
    if ($Text -match "($months)[ _-]?(\d{4})") { return ('{0} {1}' -f $Matches[1], $Matches[2]) }
    if ($Text -match '(\d{4})[ _-](\d{2})') {
        $name = [System.Globalization.CultureInfo]::CurrentCulture.DateTimeFormat.GetMonthName([int]$Matches[2])
        return ('{0} {1}' -f $name, $Matches[1])
    }
    return $null
}

function Get-OsFamily {
    # Classify an OS string into Windows / Linux / Other.  Adjust keywords freely.
    param([string]$OsText)
    $n = Get-NormalKey $OsText
    if ($n -eq '') { return 'Other' }
    if ($n -match 'windows|microsoft|winsrv|windowsserver|hyperv|w2k|wserver') { return 'Windows' }
    if ($n -match 'linux|ubuntu|debian|rhel|redhat|centos|rocky|almalinux|alma|oraclelinux|amazonlinux|amzn|suse|sles|opensuse|fedora|photon|coreos') { return 'Linux' }
    return 'Other'
}

function Get-DonutSvg {
    param([int]$Completed, [int]$Pending, [int]$Failed, [int]$Unknown, [int]$Excluded, [int]$Total)
    $P = $Palette
    $cx = 100; $cy = 100; $rr = 80
    $circ = [math]::Round(2 * [math]::PI * $rr, 3)
    $defs = @(
        @{ v = $Completed; c = $P.Green },
        @{ v = $Pending;   c = $P.Amber },
        @{ v = $Failed;    c = $P.Red },
        @{ v = $Excluded;  c = $P.Grey },
        @{ v = $Unknown;   c = '#B0B7C0' }
    ) | Where-Object { $_.v -gt 0 }
    $segs = ''
    $acc = 0.0
    if ($Total -gt 0 -and $defs.Count -gt 0) {
        foreach ($s in $defs) {
            $len = [math]::Round($circ * ($s.v / $Total), 3)
            $gap = [math]::Round($circ - $len, 3)
            $off = [math]::Round(-$acc, 3)
            $segs += "      <circle cx='$cx' cy='$cy' r='$rr' fill='none' stroke='$($s.c)' stroke-width='34' stroke-dasharray='$len $gap' stroke-dashoffset='$off' transform='rotate(-90 $cx $cy)'></circle>`n"
            $acc += $len
        }
    } else {
        $segs = "      <circle cx='$cx' cy='$cy' r='$rr' fill='none' stroke='$($P.Line)' stroke-width='34'></circle>`n"
    }
    return "<svg viewBox='0 0 200 200' width='300' height='300' role='img' aria-label='Patching status donut'>`n$segs      <text x='100' y='92' text-anchor='middle' font-size='32' font-weight='800' fill='#1F2933'>$Total</text>`n      <text x='100' y='116' text-anchor='middle' font-size='11' fill='#6B7683'>VMs</text>`n    </svg>"
}

# ======================================================================
#  AGGREGATION HELPERS (shared by day blocks and summaries)
# ======================================================================
function Get-StatusLabel {
    param([int]$InScope, [int]$Failed, [int]$Unknown, [double]$Comp, [double]$Threshold)
    if     ($InScope -eq 0)                    { return @('No In-Scope VMs', 'warn') }
    elseif ($Failed -gt 0 -or $Unknown -gt 0)  { return @('Attention Required', 'bad') }
    elseif ($Comp -ge 100)                     { return @('Fully Compliant', 'good') }
    elseif ($Comp -ge $Threshold)              { return @('On Track - Minor Exceptions', 'warn') }
    else                                       { return @('Attention Required', 'bad') }
}

function Get-Aggregate {
    # Roll a record set up into a summary hashtable.
    param($Recs, [double]$Threshold)
    $t  = @($Recs).Count
    $c  = @($Recs | Where-Object { $_.Bucket -eq 'Completed' }).Count
    $f  = @($Recs | Where-Object { $_.Bucket -eq 'Failed'    }).Count
    $p  = @($Recs | Where-Object { $_.Bucket -eq 'Pending'   }).Count
    $u  = @($Recs | Where-Object { $_.Bucket -eq 'Unknown'   }).Count
    $x  = @($Recs | Where-Object { $_.Bucket -eq 'Excluded'  }).Count
    $is = $t - $x
    $cp = if ($is -gt 0) { [math]::Round(100.0 * $c / $is, 1) } else { 0 }
    $lab = Get-StatusLabel $is $f $u $cp $Threshold
    return @{ Total = $t; Completed = $c; Failed = $f; Pending = $p; Unknown = $u
        Excluded = $x; InScope = $is; Compliance = $cp; StatusText = $lab[0]; StatusClass = $lab[1] }
}

function Get-ScopeDay {
    <#
        Funnel numbers for one OS scope (a set of IN-SCOPE VM records) at the end
        of one patching day.
          Total     = VMs still open at the START of the day (Day 1 = all in-scope)
          Completed = VMs completed ON this day
          Failed    = VMs whose final status is Failed (open every day) - constant
          Pending   = still open at END of the day, minus Failed
        $DayDate = [datetime] of the day, or $null for a single fallback day.
    #>
    param($ScopeRecs, [int]$ExcludedCount, $DayDate, [bool]$First, [double]$Threshold)

    $recsArr = @($ScopeRecs)
    $inN     = $recsArr.Count
    $isDate  = ($DayDate -is [datetime])

    if (-not $isDate) {
        $doneByEnd = @($recsArr | Where-Object { $_.Bucket -eq 'Completed' })
        $doneOnDay = $doneByEnd
    } else {
        $doneByEnd = @($recsArr | Where-Object {
                $_.Bucket -eq 'Completed' -and (
                    ($First -and -not ($_.Date -is [datetime])) -or
                    (($_.Date -is [datetime]) -and ($_.Date.Date -le $DayDate))
                )
            })
        $doneOnDay = @($doneByEnd | Where-Object {
                (-not ($_.Date -is [datetime])) -or ($_.Date.Date -eq $DayDate)
            })
    }

    $doneSet = @{}
    foreach ($x in $doneByEnd) { $doneSet[$x.RowNo] = $true }

    $failedList = @($recsArr | Where-Object { $_.Bucket -eq 'Failed' } | Sort-Object HostName)
    $failedCnt  = $failedList.Count

    $doneBefore  = $doneByEnd.Count - $doneOnDay.Count
    $openStart   = $inN - $doneBefore
    $openEnd     = $inN - $doneByEnd.Count
    $completedDay = $doneOnDay.Count
    $pendingDay  = $openEnd - $failedCnt
    if ($pendingDay -lt 0) { $pendingDay = 0 }
    $comp = if ($openStart -gt 0) { [math]::Round(100.0 * $completedDay / $openStart, 1) } else { 0 }
    $lab  = Get-StatusLabel $openStart $failedCnt 0 $comp $Threshold

    $pendingList = @($recsArr | Where-Object {
            $_.Bucket -ne 'Failed' -and -not $doneSet.ContainsKey($_.RowNo)
        } | Sort-Object HostName)

    return @{
        Total = $openStart; Completed = $completedDay; Failed = $failedCnt; Pending = $pendingDay
        Unknown = 0; Excluded = $ExcludedCount; InScope = $openStart
        Compliance = $comp; StatusText = $lab[0]; StatusClass = $lab[1]
        CompletedList = @($doneOnDay | Sort-Object HostName)
        PendingList   = $pendingList
        FailedList    = $failedList
        DoneByEnd     = $doneByEnd.Count
    }
}

# ======================================================================
#  HTML BUILDER
# ======================================================================
function Format-Summary {
    param([hashtable]$S, [string]$Heading, [string]$Note, [string]$Extra = '', [string]$Table = '', [string]$Day = '')
    $P = $Palette
    $noteHtml = if ($Note) { "`n    <p class=""sum-note"">$Note</p>" } else { '' }
    if ($Table) { $noteHtml += "`n$Table" }
    return @"
  <div class="panel summary$Extra" data-day="$Day">
    <h2>$Heading</h2>
    <div class="sum-row">
      <div class="sum"><span>Total VMs</span><b>$($S.Total)</b></div>
      <div class="sum"><span>Completed</span><b style="color:$($P.Green)">$($S.Completed)</b></div>
      <div class="sum"><span>Failed</span><b style="color:$($P.Red)">$($S.Failed)</b></div>
      <div class="sum"><span>Pending</span><b style="color:$($P.Amber)">$($S.Pending)</b></div>
      <div class="sum"><span>Excluded</span><b style="color:$($P.Grey)">$($S.Excluded)</b></div>
      <div class="sum"><span>Overall Status</span><b class="$($S.StatusClass)">$([string](ConvertTo-HtmlSafe $S.StatusText))</b></div>
    </div>$noteHtml
  </div>

"@
}

function Format-OsBlock {
    param([object]$b, [string]$DayText)

    $P = $Palette
    $blocksHtml = ''
    if ($true) {
        $total = [int]$b.Total; $completed = [int]$b.Completed; $failed = [int]$b.Failed
        $pending = [int]$b.Pending; $unknown = [int]$b.Unknown; $excluded = [int]$b.Excluded
        $sCls = $b.StatusClass
        $sTxt = ConvertTo-HtmlSafe $b.StatusText
        $sCol = switch ($sCls) { 'good' { $P.Green } 'warn' { $P.Amber } default { $P.Red } }
        $famU = ([string]$b.Family).ToUpperInvariant()
        $pendLbl = if ($unknown -gt 0) { "incl. $unknown unknown" } else { 'Not started / in progress' }
        $donut = Get-DonutSvg -Completed $completed -Pending $pending -Failed $failed -Unknown $unknown -Excluded $excluded -Total $total
        $exclLegend = if ($excluded -gt 0) { "`n            <span><i style=""background:$($P.Grey)""></i>Excluded <b>$excluded</b></span>" } else { '' }

        # -- completed VMs : scrollable table  VM Name | Patching Date --
        $doneRows = ''
        foreach ($v in ($b.CompletedVMs | Sort-Object HostName)) {
            $d = if ($v.Date -is [datetime]) { $v.Date.ToString($DateFormat, $EnCulture) } else { 'NA' }
            $doneRows += "            <tr><td>$([string](ConvertTo-HtmlSafe $v.HostName))</td><td>$d</td></tr>`n"
        }
        if ($doneRows) {
            $doneSection = @"
        <p class="mini-cap">Completed VMs ($completed)</p>
        <div class="scroll-wrap">
          <table class="lst"><thead><tr><th>VM Name</th><th>Patching Date</th></tr></thead>
          <tbody>
$doneRows          </tbody></table>
        </div>
"@
        } else {
            $doneSection = '        <div class="muted">No completed VMs.</div>'
        }

        # -- pending / not-started VMs : scrollable table  VM Name  ("NA" when none) --
        $pendRows = ''
        foreach ($v in ($b.PendingVMs | Sort-Object HostName)) {
            $why = [string](ConvertTo-HtmlSafe $v.Justification)
            if (-not $why -and $v.Bucket -eq 'Completed' -and $v.Date -is [datetime]) { $why = 'Not started yet - patched later, on ' + $v.Date.ToString($DateFormat, $EnCulture) }
            if (-not $why) { $why = 'Not started yet' }
            $pendRows += "          <tr><td>$([string](ConvertTo-HtmlSafe $v.HostName))</td><td class=""just"">$why</td></tr>`n"
        }
        if ($pendRows) {
            $pendCount = $b.PendingVMs.Count
            $pendSection = @"
      <p class="mini-cap">$pendCount VM(s)</p>
      <div class="scroll-wrap">
        <table class="lst"><thead><tr><th>VM Name</th><th>Justification</th></tr></thead>
        <tbody>
$pendRows        </tbody></table>
      </div>
"@
        } else {
            $pendSection = '      <div class="na-box">NA</div>'
        }

        # -- excluded VMs : VM Name | Justification (from the Notes column) --
        $exclPanel = ''
        if (@($b.ExcludedVMs).Count -gt 0) {
            $exclRows = ''
            foreach ($v in $b.ExcludedVMs) {
                $why = [string](ConvertTo-HtmlSafe $v.Notes)
                if (-not $why) { $why = '<span class="muted">&ndash;</span>' }
                $exclRows += "          <tr><td>$([string](ConvertTo-HtmlSafe $v.HostName))</td><td class=""just"">$why</td></tr>`n"
            }
            $exclCount = @($b.ExcludedVMs).Count
            $exclPanel = @"
    <div class="panel" data-kind="excluded">
      <h2>Excluded VMs &mdash; as per management</h2>
      <p class="mini-cap">$exclCount VM(s)</p>
      <div class="scroll-wrap">
        <table class="lst"><thead><tr><th>VM Name</th><th>Justification (Notes)</th></tr></thead>
        <tbody>
$exclRows        </tbody></table>
      </div>
    </div>

"@
        }

        # -- OS breakdown bars --
        $osRows = ''
        if ($b.OsBreakdown.Count -gt 0) {
            $osMax = ($b.OsBreakdown | Measure-Object -Property Count -Maximum).Maximum
            foreach ($o in $b.OsBreakdown) {
                $w = if ($osMax -gt 0) { [math]::Round(100 * $o.Count / $osMax, 1) } else { 0 }
                $on = ConvertTo-HtmlSafe $o.Name
                $osRows += "      <div class=""os-row""><div class=""os-name"" title=""$on"">$on</div><div class=""os-bar""><div class=""os-fill"" style=""width:$w%""></div></div><div class=""os-count"">$($o.Count)</div></div>`n"
            }
        } else {
            $osRows = '      <div class="muted">No OS information available.</div>'
        }

        # -- exceptions : FAILED VMs only (pending/not-started are shown above) --
        $exRows = ''
        foreach ($e in $b.Exceptions) {
            $issue = [string](ConvertTo-HtmlSafe $e.Remarks)
            if (-not $issue) { $issue = [string](ConvertTo-HtmlSafe $e.Notes) }
            if (-not $issue) {
                $rawTrim = ([string]$e.StatusText).Trim()
                $rawKey  = Get-NormalKey $rawTrim
                if ($rawTrim -and $rawKey -ne 'failed' -and $rawKey -ne 'fail' -and $rawKey -ne 'failure') {
                    $issue = [string](ConvertTo-HtmlSafe $rawTrim)
                } else {
                    $issue = '<span class="muted">Not specified in sheet</span>'
                }
            }
            $exRows += "            <tr><td>$([string](ConvertTo-HtmlSafe $e.HostName))</td><td>$([string](ConvertTo-HtmlSafe $e.IP))</td><td>$([string](ConvertTo-HtmlSafe $e.OS))</td><td>$([string](ConvertTo-HtmlSafe $e.TechOwner))</td><td><span class=""badge b-red"">Failed</span></td><td>$issue</td></tr>`n"
        }
        if ($exRows) {
            $exSection = @"
      <table class="ex-table"><thead><tr><th>HostName</th><th>IP Address</th><th>OS</th><th>Technical Owner</th><th>Status</th><th>Issue</th></tr></thead>
        <tbody>
$exRows        </tbody></table>
"@
        } else {
            $exSection = '      <div class="all-clear">&#10004;&nbsp; No Failed VMs &ndash; nothing requires attention in this section</div>'
        }

        $blocksHtml += @"
  <section class="os-block" data-os="$($b.Family)">
    <div class="os-band">OS &ndash; $famU</div>

    <div class="kpi">
      <div class="kpi-card"><div class="kpi-accent" style="background:$($P.SlateHi)"></div>
        <div class="kpi-label">Total $famU VMs</div><div class="kpi-value">$total</div>
        <div class="kpi-sub">&nbsp;</div></div>
      <div class="kpi-card"><div class="kpi-accent" style="background:$($P.Green)"></div>
        <div class="kpi-label">Completed</div><div class="kpi-value" style="color:$($P.Green)">$completed</div>
        <div class="kpi-sub">Successfully patched</div></div>
      <div class="kpi-card"><div class="kpi-accent" style="background:$($P.Red)"></div>
        <div class="kpi-label">Failed</div><div class="kpi-value" style="color:$($P.Red)">$failed</div>
        <div class="kpi-sub">Patching errors</div></div>
      <div class="kpi-card"><div class="kpi-accent" style="background:$($P.Amber)"></div>
        <div class="kpi-label">Pending</div><div class="kpi-value" style="color:$($P.Amber)">$pending</div>
        <div class="kpi-sub">$pendLbl</div></div>
      <div class="kpi-card"><div class="kpi-accent" style="background:$($P.Grey)"></div>
        <div class="kpi-label">Excluded</div><div class="kpi-value" style="color:$($P.Grey)">$excluded</div>
        <div class="kpi-sub">Excluded as per management</div></div>
      <div class="kpi-card"><div class="kpi-accent" style="background:$sCol"></div>
        <div class="kpi-label">Overall Status</div><div class="kpi-status $sCls">$sTxt</div>
        <div class="kpi-sub">On in-scope VMs (Total &minus; Excluded)</div></div>
    </div>

    <div class="panel" data-kind="completed">
      <h2>Patching Status Overview</h2>
      <div class="so-grid">
        <div class="donut-box">
    $donut
          <div class="legend">
            <span><i style="background:$($P.Green)"></i>Completed <b>$completed</b></span>
            <span><i style="background:$($P.Amber)"></i>Pending <b>$pending</b></span>
            <span><i style="background:$($P.Red)"></i>Failed <b>$failed</b></span>$exclLegend
          </div>
        </div>
        <div class="done-box">
$doneSection        </div>
      </div>
    </div>

    <div class="panel" data-kind="os">
      <h2>Operating System Breakdown</h2>
$osRows    </div>

    <div class="panel" data-kind="pending">
      <h2>Pending / Not Started VMs</h2>
$pendSection
    </div>

$exclPanel
    <div class="panel" data-kind="failed">
      <h2>Exceptions / Attention Required</h2>
$exSection
    </div>
  </section>

"@
    }
    return $blocksHtml
}

# ======================================================================
#  MAIN HTML BUILDER  --  header + per-day blocks + cumulative summaries
# ======================================================================
function Build-DashboardHtml {
    param([hashtable]$Ctx)

    $P = $Palette
    $safeTitle = ConvertTo-HtmlSafe $Ctx.Title
    $safeEng   = ConvertTo-HtmlSafe $Ctx.EngineerDisplay
    $safeMon   = ConvertTo-HtmlSafe $Ctx.MonthDisplay
    $crLine = ''
    foreach ($cr in @(@($Ctx.CRNumber, $Ctx.CRDescription), @($Ctx.CR2Number, $Ctx.CR2Description))) {
        if (-not $cr[0]) { continue }
        $desc = if ($cr[1]) { " <span class=""cr-desc"">&ndash; $(ConvertTo-HtmlSafe $cr[1])</span>" } else { '' }
        $crLine += "    <p class=""cr-line"">CR: <b>$(ConvertTo-HtmlSafe $cr[0])</b>$desc</p>`n"
    }

    $body = ''
    $dayNum = 0
    foreach ($day in $Ctx.Days) {
        $dayNum++
        $dn = ConvertTo-HtmlSafe $day.DayName
        $dt = ConvertTo-HtmlSafe $day.DateText
        $nameBit = if ($dn) { " &middot; $dn" } else { '' }
        $body += @"
  <section class="day" data-day="$dayNum">
  <div class="day-banner">
    <div class="day-name">Day $dayNum$nameBit</div>
    <div class="day-date">$dt</div>
  </div>

"@
        foreach ($b in $day.Blocks) { $body += (Format-OsBlock -b $b -DayText $day.DateText) }
        $body += "  </section>`n`n"
    }

    # ---- all summaries at the bottom: Day 1, Day 2, ... then Cumulative / Overall ----
    $dayNum = 0
    foreach ($day in $Ctx.Days) {
        $dayNum++
        $dt = '<span class="dt">' + (ConvertTo-HtmlSafe $day.DateText) + '</span>'
        $body += (Format-Summary $day.DaySummary ("Day $dayNum Summary &mdash; $dt  (Windows + Linux)") $day.DayNote -Day "$dayNum")
    }
    $lastDay = @($Ctx.Days)[-1]
    $lastDt  = '<span class="dt">' + (ConvertTo-HtmlSafe $lastDay.DateText) + '</span>'
    if ($Ctx.OverallMode) {
        $body += (Format-Summary $Ctx.MonthSummary ("Overall Summary &mdash; Day 1 to Day $dayNum (Windows + Linux)") $Ctx.MonthNote ' monthend')
    } elseif ($lastDay.CumSummary) {
        $body += (Format-Summary $lastDay.CumSummary ("Cumulative Summary &mdash; Day 1 to Day $dayNum (through $lastDt)") $lastDay.CumNote ' cumulative')
    }

    # ---- data-quality notes -------------------------------------
    $dq = ''
    if ($Ctx.DataQuality.Count -gt 0) {
        foreach ($n in $Ctx.DataQuality) { $dq += "            <li>$([string](ConvertTo-HtmlSafe $n))</li>`n" }
        $dqSection = "        <details class=""dq""><summary>Data-quality notes ($($Ctx.DataQuality.Count))</summary>`n          <ul>`n$dq          </ul>`n        </details>"
    } else {
        $dqSection = '        <div class="dq-clean">No data-quality issues detected in the workbook.</div>'
    }

    # ---- filter bar options -------------------------------------
    $dayOpts = ''
    $dn = 0
    foreach ($day in $Ctx.Days) {
        $dn++
        $dayOpts += "<option value=""$dn"">Day $dn &middot; $(ConvertTo-HtmlSafe $day.DateText)</option>"
    }
    $osOpts = ''
    foreach ($fam in @($Ctx.Days | ForEach-Object { $_.Blocks } | ForEach-Object { $_.Family } | Select-Object -Unique)) {
        $osOpts += "<option value=""$fam"">$fam</option>"
    }
    $logoBar = ''
    if ($Ctx.LeftLogo -or $Ctx.RightLogo) {
        $imgL = if ($Ctx.LeftLogo)  { "<img src=""$($Ctx.LeftLogo)"" alt=""Logo"">" }  else { '<span></span>' }
        $imgR = if ($Ctx.RightLogo) { "<img src=""$($Ctx.RightLogo)"" alt=""Logo"">" } else { '<span></span>' }
        $logoBar = "  <div class=""logo-bar"">$imgL$imgR</div>"
    }

    $genStamp   = ConvertTo-HtmlSafe $Ctx.Generated
    $srcName    = ConvertTo-HtmlSafe $Ctx.SourceFile
    $sheetName  = ConvertTo-HtmlSafe $Ctx.Worksheet

$css = @'
  :root{--ink:#1F2933;--line:#E3E8EF;--muted:#6B7683;--bg:#F4F6F9;}
  *{box-sizing:border-box;}
  body{margin:0;background:var(--bg);color:var(--ink);
       font-family:-apple-system,"Segoe UI",Roboto,Helvetica,Arial,sans-serif;line-height:1.45;}
  .wrap{max-width:1180px;margin:0 auto;padding:28px;}
  header.hero{background:linear-gradient(135deg,#0F2A43 0%,#1D4E79 100%);color:#fff;
       border-radius:14px;padding:34px 40px;box-shadow:0 10px 30px rgba(15,42,67,.18);}
  .logo-bar{display:flex;align-items:center;justify-content:space-between;gap:24px;
       background:linear-gradient(180deg,#FFFFFF 0%,#EEF2F6 100%);border:1px solid var(--line);
       border-bottom:5px solid #6AA31F;border-radius:14px;padding:18px 34px;margin-bottom:16px;
       box-shadow:0 6px 18px rgba(31,41,51,.06);}
  .logo-bar img{display:block;width:250px;height:150px;max-width:44%;object-fit:contain;}
  .filters{position:sticky;top:0;z-index:20;display:flex;flex-wrap:wrap;align-items:flex-end;gap:12px 16px;
       background:#fff;border:1px solid var(--line);border-radius:12px;padding:12px 16px;margin-top:16px;
       box-shadow:0 6px 18px rgba(31,41,51,.08);}
  .f-item{display:flex;flex-direction:column;gap:4px;}
  .f-item label{font-size:11px;font-weight:700;text-transform:uppercase;letter-spacing:.5px;color:var(--muted);}
  .f-item input,.f-item select{font:inherit;font-size:13px;padding:7px 10px;border:1px solid #CBD5E1;border-radius:8px;
       background:#fff;color:var(--ink);min-width:150px;}
  .f-item input[type=search]{min-width:280px;}
  .f-btn{font:inherit;font-size:13px;font-weight:700;padding:8px 16px;border:0;border-radius:8px;background:#1D4E79;
       color:#fff;cursor:pointer;}
  .f-btn:hover{background:#0F2A43;}
  .f-count{font-size:12.5px;color:var(--muted);font-weight:600;margin-left:auto;align-self:center;}
  .f-hidden{display:none!important;}
  tr.col-filter th{background:#F8FAFC!important;padding:4px 6px!important;}
  tr.col-filter input{width:100%;min-width:60px;font:inherit;font-size:11.5px;padding:4px 6px;border:1px solid #CBD5E1;
       border-radius:6px;font-weight:400;color:var(--ink);}
  th.sortable{cursor:pointer;user-select:none;}
  th.sortable:after{content:" \2195";opacity:.35;font-size:11px;}
  th.sort-asc:after{content:" \2191";opacity:1;} th.sort-desc:after{content:" \2193";opacity:1;}
  .ex-table tr.col-filter th{background:#E8EEF5!important;}
  .f-shown{font-weight:600;color:#1D4E79;text-transform:none;letter-spacing:0;}
  tr.f-none td{color:var(--muted);font-style:italic;text-align:center;}
  .day{display:block;}
  .dt{text-transform:none;}
  .report-h1{font-size:34px;font-weight:800;letter-spacing:.4px;margin:0;line-height:1.15;}
  .engineer{font-size:20px;font-weight:600;margin:12px 0 0;color:#DCE7F2;}
  .engineer b{color:#fff;}
  .cr-line{font-size:18px;font-weight:600;margin:6px 0 0;color:#DCE7F2;}
  .cr-line b{color:#fff;letter-spacing:.5px;}
  .cr-desc{font-weight:500;color:#DCE7F2;}
  .report-month{font-size:20px;font-weight:700;margin:6px 0 0;color:#fff;}
  .day-banner{background:linear-gradient(135deg,#0B4F5C 0%,#13898C 100%);color:#fff;border-radius:12px;
       padding:18px 30px;margin:44px 0 6px;box-shadow:0 8px 22px rgba(11,79,92,.22);}
  .day:first-of-type .day-banner{margin-top:22px;}
  .day-name{font-size:13px;font-weight:700;text-transform:uppercase;letter-spacing:3px;color:#BDE7E5;}
  .day-date{font-size:32px;font-weight:800;margin-top:2px;letter-spacing:.5px;}
  .os-band{font-size:26px;font-weight:800;letter-spacing:2px;text-transform:uppercase;color:#0F2A43;
       margin:26px 0 4px;padding-bottom:8px;border-bottom:3px solid #1D4E79;}
  .os-sub{font-size:12px;color:var(--muted);margin:0 0 6px;font-weight:600;}
  .summary.cumulative{border:2px solid #1D4E79;}
  .summary.monthend{border:2px solid #0F2A43;background:#FBFCFE;}
  .kpi{display:grid;grid-template-columns:repeat(6,1fr);gap:14px;margin:14px 0 10px;}
  .kpi-card{position:relative;background:#fff;border:1px solid var(--line);border-radius:12px;
       padding:18px 16px 16px;overflow:hidden;box-shadow:0 2px 6px rgba(31,41,51,.04);}
  .kpi-accent{position:absolute;top:0;left:0;right:0;height:5px;}
  .kpi-label{font-size:12px;font-weight:700;text-transform:uppercase;letter-spacing:.6px;color:var(--muted);}
  .kpi-value{font-size:34px;font-weight:800;margin-top:6px;}
  .kpi-status{font-size:17px;font-weight:800;margin-top:10px;}
  .kpi-sub{font-size:11px;color:var(--muted);margin-top:6px;}
  .kpi-status.good{color:#1F8A4C;} .kpi-status.warn{color:#C77700;} .kpi-status.bad{color:#C0392B;}
  .panel{background:#fff;border:1px solid var(--line);border-radius:12px;padding:20px 22px;margin-top:18px;
       box-shadow:0 2px 6px rgba(31,41,51,.04);}
  h2{font-size:15px;text-transform:uppercase;letter-spacing:.7px;margin:0 0 16px;color:#334155;}
  .so-grid{display:grid;grid-template-columns:330px 1fr;gap:28px;align-items:start;}
  .donut-box{display:flex;flex-direction:column;align-items:center;}
  .done-box{display:flex;flex-direction:column;min-width:0;}
  .legend{display:flex;flex-wrap:wrap;gap:10px 18px;margin-top:14px;font-size:13px;justify-content:center;}
  .legend i{display:inline-block;width:12px;height:12px;border-radius:3px;margin-right:6px;vertical-align:middle;}
  .legend b{margin-left:4px;}
  .mini-cap{font-size:11.5px;font-weight:700;text-transform:uppercase;letter-spacing:.4px;color:var(--muted);margin:0 0 10px;}
  .scroll-wrap{max-height:300px;overflow-y:auto;border:1px solid var(--line);border-radius:8px;}
  table.lst{width:100%;border-collapse:collapse;font-size:12px;}
  .lst th{position:sticky;top:0;background:#EEF2F7;color:#334155;text-align:left;padding:7px 10px;font-weight:700;}
  .lst td{padding:5px 10px;border-bottom:1px solid var(--line);white-space:nowrap;}
  .lst tr:nth-child(even){background:#FAFBFD;}
  .lst td.just{white-space:normal;min-width:260px;}
  .na-box{background:#F4F6F9;border:1px solid var(--line);color:var(--muted);font-weight:800;font-size:15px;
       letter-spacing:1px;padding:16px;border-radius:10px;text-align:center;}
  .summary{padding:30px 32px;}
  .summary h2{font-size:20px;margin-bottom:22px;}
  .sum-row{display:flex;flex-wrap:wrap;gap:24px 56px;align-items:flex-end;}
  .sum{display:flex;flex-direction:column;gap:4px;}
  .sum span{color:var(--muted);text-transform:uppercase;letter-spacing:.5px;font-weight:700;font-size:13px;}
  .sum b{font-size:46px;font-weight:800;color:#1F2933;line-height:1;}
  .sum b.good{color:#1F8A4C;} .sum b.warn{color:#C77700;} .sum b.bad{color:#C0392B;}
  .sum b.bad,.sum b.good,.sum b.warn{font-size:30px;}
  .sum-note{font-size:13.5px;color:var(--muted);margin:20px 0 0;}
  table.prog{width:100%;border-collapse:collapse;font-size:13px;margin-top:22px;}
  .prog th{background:#0F2A43;color:#fff;text-align:left;padding:9px 12px;font-weight:600;}
  .prog td{padding:8px 12px;border-bottom:1px solid var(--line);}
  .prog tr:nth-child(even){background:#FAFBFD;}
  .prog .c-done{color:#1F8A4C;font-weight:700;} .prog .c-pend{color:#C77700;font-weight:700;} .prog .c-fail{color:#C0392B;font-weight:700;}
  .os-row{display:grid;grid-template-columns:230px 1fr 46px;align-items:center;gap:12px;margin-bottom:9px;font-size:13px;}
  .os-name{white-space:nowrap;overflow:hidden;text-overflow:ellipsis;color:#334155;}
  .os-bar{background:#EEF2F7;border-radius:6px;height:16px;overflow:hidden;}
  .os-fill{height:100%;background:#1D4E79;border-radius:6px;}
  .os-count{text-align:right;font-weight:700;}
  table.ex-table{width:100%;border-collapse:collapse;font-size:13px;}
  .ex-table th{background:#0F2A43;color:#fff;text-align:left;padding:10px 12px;font-weight:600;}
  .ex-table td{padding:9px 12px;border-bottom:1px solid var(--line);}
  .ex-table tr:nth-child(even){background:#FAFBFD;}
  .badge{display:inline-block;padding:3px 10px;border-radius:20px;font-size:12px;font-weight:700;color:#fff;}
  .badge.b-red{background:#C0392B;} .badge.b-amber{background:#C77700;} .badge.b-grey{background:#6B7683;}
  .all-clear{background:#E9F6EE;border:1px solid #B7E1C6;color:#1F8A4C;font-weight:700;font-size:14px;
       padding:14px 16px;border-radius:10px;text-align:center;}
  .muted{color:var(--muted);font-size:13px;}
  footer{margin-top:24px;font-size:12px;color:var(--muted);}
  .dq{margin-top:10px;} .dq summary{cursor:pointer;font-weight:700;color:#C77700;}
  .dq ul{margin:10px 0 0;padding-left:20px;} .dq li{margin-bottom:4px;}
  .dq-clean{margin-top:10px;color:#1F8A4C;font-size:13px;font-weight:600;}
  @media (max-width:960px){.kpi{grid-template-columns:repeat(3,1fr);}.so-grid{grid-template-columns:1fr;}
       .report-h1{font-size:26px;}.os-row{grid-template-columns:140px 1fr 40px;}
       .logo-bar img{width:150px;height:90px;}}
  @media print{
     body{background:#fff;}
     .wrap{max-width:100%;padding:0;}
     header.hero,.kpi-card,.panel{box-shadow:none;}
     header.hero{-webkit-print-color-adjust:exact;print-color-adjust:exact;}
     .panel,.kpi-card,.ex-table tr,.lst tr{page-break-inside:avoid;}
     .filters,tr.col-filter,tr.f-none{display:none!important;}
     .f-hidden{display:revert!important;}
     th.sortable:after{content:""!important;}
     .logo-bar{box-shadow:none;}
     .day-banner{-webkit-print-color-adjust:exact;print-color-adjust:exact;}
     .scroll-wrap{max-height:none;overflow:visible;}
     *{-webkit-print-color-adjust:exact;print-color-adjust:exact;}
  }
'@

$FilterJs = @'
(function () {
  'use strict';
  var $ = function (id) { return document.getElementById(id); };
  var all = function (sel, root) { return [].slice.call((root || document).querySelectorAll(sel)); };
  var tables = all('table.lst, table.ex-table');
  var norm = function (t) { return (t || '').toLowerCase().replace(/\s+/g, ' ').trim(); };

  // per-table: sortable headers + a filter box under every column
  tables.forEach(function (t) {
    var head = t.tHead && t.tHead.rows[0];
    if (!head || !t.tBodies.length) return;
    var fr = document.createElement('tr');
    fr.className = 'col-filter';
    [].forEach.call(head.cells, function (th, i) {
      th.classList.add('sortable');
      th.title = 'Click to sort';
      th.addEventListener('click', function () { sortBy(t, i, th); });
      var c = document.createElement('th'), inp = document.createElement('input');
      inp.type = 'search'; inp.placeholder = 'Filter...'; inp.setAttribute('data-col', i);
      inp.addEventListener('input', apply);
      c.appendChild(inp); fr.appendChild(c);
    });
    t.tHead.appendChild(fr);
    var cap = t.closest('.panel, .done-box') && t.closest('.panel, .done-box').querySelector('.mini-cap');
    if (cap) { var sp = document.createElement('span'); sp.className = 'f-shown'; cap.appendChild(sp); t._shown = sp; }
  });

  function cellValue(row, i) { var c = row.cells[i]; return c ? norm(c.textContent) : ''; }
  function sortBy(t, i, th) {
    var asc = !th.classList.contains('sort-asc');
    [].forEach.call(th.parentNode.cells, function (h) { h.classList.remove('sort-asc', 'sort-desc'); });
    th.classList.add(asc ? 'sort-asc' : 'sort-desc');
    var body = t.tBodies[0];
    var rows = [].slice.call(body.rows).filter(function (r) { return !r.classList.contains('f-none'); });
    rows.sort(function (a, b) {
      var x = cellValue(a, i), y = cellValue(b, i);
      return (asc ? 1 : -1) * x.localeCompare(y, undefined, { numeric: true });
    });
    rows.forEach(function (r) { body.appendChild(r); });
    [].slice.call(body.querySelectorAll('tr.f-none')).forEach(function (r) { body.appendChild(r); });
    apply();
  }

  // the filter bar sits right under the day header of the first visible day
  function placeBar(day) {
    var sec = day ? document.querySelector('section.day[data-day="' + day + '"]') : document.querySelector('section.day');
    var ban = sec && sec.querySelector('.day-banner');
    if (ban && ban.nextSibling !== $('filters')) ban.parentNode.insertBefore($('filters'), ban.nextSibling);
  }

  function apply() {
    var words = norm($('fSearch').value).split(' ').filter(Boolean);
    var day = $('fDay').value, os = $('fOs').value, kind = $('fKind').value;
    placeBar(day);
    all('section.day').forEach(function (s) { s.classList.toggle('f-hidden', !!day && s.getAttribute('data-day') !== day); });
    all('.summary[data-day]').forEach(function (p) {
      var d = p.getAttribute('data-day');
      p.classList.toggle('f-hidden', !!day && d !== '' && d !== day);
    });
    all('section.os-block').forEach(function (b) { b.classList.toggle('f-hidden', !!os && b.getAttribute('data-os') !== os); });
    all('section.os-block .panel[data-kind]').forEach(function (p) {
      p.classList.toggle('f-hidden', !!kind && p.getAttribute('data-kind') !== kind);
    });
    var shown = 0, total = 0;
    tables.forEach(function (t) {
      if (!t.tBodies.length) return;
      var cols = all('tr.col-filter input', t).map(function (i) { return { i: +i.getAttribute('data-col'), v: norm(i.value) }; })
                   .filter(function (c) { return c.v; });
      var vis = 0, n = 0, none = null;
      [].forEach.call(t.tBodies[0].rows, function (r) {
        if (r.classList.contains('f-none')) { none = r; return; }
        n++;
        var txt = norm(r.textContent);
        var ok = words.every(function (w) { return txt.indexOf(w) >= 0; }) &&
                 cols.every(function (c) { return cellValue(r, c.i).indexOf(c.v) >= 0; });
        r.classList.toggle('f-hidden', !ok);
        if (ok) vis++;
      });
      if (!vis && n) {
        if (!none) {
          none = t.tBodies[0].insertRow(); none.className = 'f-none';
          var td = none.insertCell(); td.colSpan = t.tHead.rows[0].cells.length; td.textContent = 'No matching VMs';
        }
        none.classList.remove('f-hidden');
      } else if (none) { none.classList.add('f-hidden'); }
      if (t._shown) t._shown.textContent = (vis === n) ? '' : '  \u2014 ' + vis + ' of ' + n + ' shown';
      if (t.offsetParent !== null || !t.closest('.f-hidden')) { shown += t.closest('.f-hidden') ? 0 : vis; total += t.closest('.f-hidden') ? 0 : n; }
    });
    var active = words.length || day || os || kind || all('tr.col-filter input').some(function (i) { return i.value; });
    $('fCount').textContent = active ? ('Showing ' + shown + ' of ' + total + ' rows in the visible sections') : '';
  }

  ['fSearch', 'fDay', 'fOs', 'fKind'].forEach(function (id) {
    $(id).addEventListener(id === 'fSearch' ? 'input' : 'change', apply);
  });
  placeBar('');
  $('fReset').addEventListener('click', function () {
    ['fSearch', 'fDay', 'fOs', 'fKind'].forEach(function (id) { $(id).value = ''; });
    all('tr.col-filter input').forEach(function (i) { i.value = ''; });
    apply();
  });
})();
'@

$html = @"
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>$safeTitle - $safeMon</title>
<style>
$css
</style>
</head>
<body>
<div class="wrap">

$logoBar
  <header class="hero">
    <h1 class="report-h1">$safeTitle</h1>
    <p class="engineer"><b>$safeEng</b></p>
$crLine    <p class="report-month">$safeMon</p>
  </header>

  <div class="filters" id="filters">
    <div class="f-item"><label for="fSearch">Search</label><input id="fSearch" type="search" placeholder="VM name, IP, OS, owner, issue, note..."></div>
    <div class="f-item"><label for="fDay">Patching day</label><select id="fDay"><option value="">All days</option>$dayOpts</select></div>
    <div class="f-item"><label for="fOs">OS</label><select id="fOs"><option value="">All OS</option>$osOpts</select></div>
    <div class="f-item"><label for="fKind">Show</label><select id="fKind"><option value="">All sections</option><option value="completed">Completed VMs</option><option value="pending">Pending VMs</option><option value="failed">Failed VMs</option><option value="excluded">Excluded VMs</option></select></div>
    <button class="f-btn" id="fReset" type="button">Reset filters</button>
    <span class="f-count" id="fCount"></span>
  </div>

$body
  <footer>
$dqSection
    <p style="margin-top:14px;">
      Generated $genStamp from <b>$srcName</b> (worksheet: $sheetName) &middot; script build $(ConvertTo-HtmlSafe $Ctx.Build).
      All figures are calculated directly from the source workbook. This report is read-only; the workbook was not modified.
    </p>
  </footer>

</div>
<script>
$FilterJs
</script>
</body>
</html>
"@

    return $html
}

# ======================================================================
#  MAIN
# ======================================================================
try {
    # ---- 0. resolve paths & logging -------------------------------
    if (-not (Test-Path -LiteralPath $InputExcel)) {
        throw "Input Excel file not found: $InputExcel"
    }
    $InputExcel = (Resolve-Path -LiteralPath $InputExcel).Path
    $ext = [System.IO.Path]::GetExtension($InputExcel)
    if ($ext -notmatch '^\.xls[xm]?$') {
        throw "Unsupported file type '$ext'. Provide an .xlsx or .xlsm workbook."
    }

    if (-not $OutputFolder) {
        $OutputFolder = Join-Path (Split-Path -Parent $InputExcel) 'PatchingReports'
    }
    if (-not (Test-Path -LiteralPath $OutputFolder)) {
        New-Item -ItemType Directory -Path $OutputFolder -Force | Out-Null
    }
    $OutputFolder = (Resolve-Path -LiteralPath $OutputFolder).Path
    $script:LogFile = Join-Path $OutputFolder ('Generate-PatchingDashboard_{0:yyyyMMdd_HHmmss}.log' -f (Get-Date))

    Write-Log "==== Patching Dashboard generation started (script build $ScriptBuild) ===="
    Write-Log "Input workbook : $InputExcel"
    Write-Log "Output folder  : $OutputFolder"

    # ---- 0b. last day of the patching activity? ------------------
    if (-not $PSBoundParameters.ContainsKey('OverallSummary')) {
        $answer = $null
        for ($try = 0; $try -lt 3 -and $answer -notmatch '^(y|yes|n|no)$'; $try++) {
            try { $answer = ([string](Read-Host 'Is it the last day of the patching activity? (Y/N)')).Trim().ToLowerInvariant() }
            catch { $answer = 'n'; Write-Log 'No console to ask - assuming it is NOT the last day.' 'WARN' }
        }
        $OverallSummary = [switch]($answer -match '^y')
    }
    if ($OverallSummary) { Write-Log 'Last day of patching: YES - the report ends with the Overall Summary.' 'OK' }
    else                 { Write-Log 'Last day of patching: NO - the report ends with the Cumulative Summary.' 'OK' }

    # ---- 1. module check ----------------------------------------
    if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
        throw "The 'ImportExcel' module is required but not installed. Run:  Install-Module ImportExcel -Scope CurrentUser"
    }
    Import-Module ImportExcel -ErrorAction Stop
    Write-Log ("ImportExcel module loaded (v{0})." -f (Get-Module ImportExcel).Version) 'OK'

    # ---- 1b. optional column-map override -----------------------
    if ($ColumnMapPath) {
        if (-not (Test-Path -LiteralPath $ColumnMapPath)) { throw "ColumnMapPath not found: $ColumnMapPath" }
        $override = Get-Content -LiteralPath $ColumnMapPath -Raw | ConvertFrom-Json
        foreach ($k in $override.PSObject.Properties.Name) {
            if ($ColumnAliases.Contains($k)) {
                $ColumnAliases[$k] = @($override.$k) + $ColumnAliases[$k]
                Write-Log "Column aliases for '$k' extended from $ColumnMapPath."
            } else {
                Write-Log "Ignoring unknown field '$k' in column map." 'WARN'
            }
        }
    }

    # ---- 2. read workbook (READ-ONLY) --------------------------
    function Import-Sheet {
        param([string]$Path, [string]$Sheet)
        $p = @{ Path = $Path; DataOnly = $true; ErrorAction = 'Stop' }
        if ($Sheet)      { $p.WorksheetName = $Sheet }
        if ($HeaderRow -gt 1) { $p.StartRow = $HeaderRow }
        Import-Excel @p
    }

    $usedTempCopy = $false
    $readPath = $InputExcel
    try {
        $sheetInfo = Get-ExcelSheetInfo -Path $readPath
    } catch {
        Write-Log "Direct open failed ($($_.Exception.Message)). Retrying on a temporary copy..." 'WARN'
        $readPath = Join-Path $env:TEMP ('patchdash_{0}{1}' -f ([guid]::NewGuid().ToString('N')), $ext)
        Copy-Item -LiteralPath $InputExcel -Destination $readPath -Force
        $usedTempCopy = $true
        $sheetInfo = Get-ExcelSheetInfo -Path $readPath
    }

    $visibleSheets = @($sheetInfo | Where-Object { $_.Hidden -notin @('Hidden', 'VeryHidden') })
    if (-not $visibleSheets) { $visibleSheets = @($sheetInfo) }

    $data = $null; $chosenSheet = $null; $cols = $null
    $candidates = if ($WorksheetName) { @($WorksheetName) } else { $visibleSheets.Name }

    foreach ($sn in $candidates) {
        try { $try = Import-Sheet -Path $readPath -Sheet $sn } catch { Write-Log "Could not read sheet '$sn': $($_.Exception.Message)" 'WARN'; continue }
        if (-not $try) { continue }
        $first = $try | Select-Object -First 1
        $propNames = $first.PSObject.Properties.Name
        $c = Resolve-Columns -PropertyNames $propNames -Aliases $ColumnAliases
        $missing = $RequiredFields | Where-Object { -not $c[$_] }
        if ($missing.Count -eq 0) {
            $data = $try; $chosenSheet = $sn; $cols = $c
            Write-Log "Using worksheet '$sn' ($([array]::IndexOf($visibleSheets.Name,$sn)+1) of $($visibleSheets.Count))." 'OK'
            break
        } else {
            Write-Log "Sheet '$sn' skipped - missing required column(s): $($missing -join ', ')." 'WARN'
        }
    }

    if ($usedTempCopy) { Remove-Item -LiteralPath $readPath -Force -ErrorAction SilentlyContinue }

    if (-not $data) {
        throw ("No worksheet contained all required columns ({0}). " -f ($RequiredFields -join ', ')) +
              "Check the header row (-HeaderRow) or extend the aliases in section 1 of the script / via -ColumnMapPath."
    }

    # ---- 3. report resolved columns ---------------------------
    Write-Log "---- Column mapping ----"
    foreach ($f in $ColumnAliases.Keys) {
        if ($f -eq 'SiteName') { Write-Log ("  {0,-15} -> (Site column ignored)" -f $f); continue }
        if ($cols[$f]) { Write-Log ("  {0,-15} -> '{1}'" -f $f, $cols[$f]) }
        else           { Write-Log ("  {0,-15} -> (not found)" -f $f) 'WARN' }
    }

    # ---- 4. project rows & validate --------------------------
    $dq = New-Object System.Collections.Generic.List[string]
    if (-not $cols.Engineer)  { $dq.Add("No Engineer / Implementer column found.") }
    if (-not $cols.StartDate -and -not $cols.CompletedDate) { $dq.Add("No patching date / completed date column found - month derived from file name / file date.") }
    if (-not $cols.OS)        { $dq.Add("No OS column found - OS breakdown will be empty.") }
    if (-not $cols.TechnicalOwner) { $dq.Add("No Technical Owner column found.") }
    if (-not $cols.IPAddress) { $dq.Add("No IP Address column found.") }
    if (-not $cols.Remarks) { $dq.Add("No Issue / Remarks column found - the Issue column for failed VMs falls back to the raw status text.") }
    if (-not $cols.Notes)   { $dq.Add("No Notes column found - excluded VMs are listed without a justification.") }

    $records   = New-Object System.Collections.Generic.List[object]
    $blankRows = 0; $noHost = 0; $dateFail = 0; $unknownStatus = 0; $justCount = 0; $rowNo = $HeaderRow

    foreach ($row in $data) {
        $rowNo++
        $h  = ConvertTo-Text (Get-Prop $row $cols.HostName)
        $st = ConvertTo-Text (Get-Prop $row $cols.Status)
        $ip = ConvertTo-Text (Get-Prop $row $cols.IPAddress)
        $os = ConvertTo-Text (Get-Prop $row $cols.OS)
        $to = ConvertTo-Text (Get-Prop $row $cols.TechnicalOwner)
        $en = ConvertTo-Text (Get-Prop $row $cols.Engineer)
        $rm = ConvertTo-Text (Get-Prop $row $cols.Remarks)
        $nt = ConvertTo-Text (Get-Prop $row $cols.Notes)
        $xc = ConvertTo-Text (Get-Prop $row $cols.Excluded)
        $sr = Resolve-SiteName (ConvertTo-Text (Get-Prop $row $cols.SiteName))
        # completed-date column wins (real date = day patched, free text = justification);
        # if it is blank, fall back to the start-patching-date column
        $drC = Get-Prop $row $cols.CompletedDate
        $drS = Get-Prop $row $cols.StartDate
        $dr  = if ((ConvertTo-Text $drC) -ne '') { $drC } else { $drS }

        if (($h -eq '') -and ($st -eq '') -and ($ip -eq '') -and ($os -eq '') -and ($to -eq '') -and ($en -eq '') -and ($sr -eq '')) {
            $blankRows++; continue
        }
        if ($h -eq '') { $noHost++; $dq.Add("Row $rowNo has no HostName (status '$st').") ; $h = '(missing hostname)' }

        $bucket = if ($st -eq '') { 'Pending' } else { Get-StatusBucket $st }
        # an explicit "Excluded" column (truthy value) overrides the status bucket
        $xk = Get-NormalKey $xc
        if ($xk -in @('y', 'yes', 'true', '1', 'x', 'excluded', 'execluded', 'exculded', 'exclude', 'exempt', 'exempted', 'outofscope', 'descoped', 'notinscope', 'permanagement')) { $bucket = 'Excluded' }

        # Date column: a real date = the day it was patched. Free text instead of a date
        # is the JUSTIFICATION for why the VM is still pending -> treat the VM as Pending.
        $date = $null
        $just = ''
        if ($cols.CompletedDate -or $cols.StartDate) {
            $date = ConvertTo-DateOrNull $dr
            $drText = ConvertTo-Text $dr
            if (-not $date -and $drText -ne '') {
                $just = $drText
                $justCount++
                if ($bucket -in @('Completed', 'Unknown', 'Pending')) { $bucket = 'Pending' }
            }
        }

        if ($bucket -eq 'Unknown') {
            $unknownStatus++
            if ($st -ne '') { $dq.Add("Row $rowNo - unrecognised status '$st' (not counted as completed).") }
        }

        $plan = ConvertTo-DateOrNull $drS
        if ($st -eq '' -and (ConvertTo-DateOrNull $drC)) { $dq.Add("Row $rowNo ($h) - Completed Date filled but Status is blank: counted as Pending.") }

        $records.Add([pscustomobject]@{
            RowNo      = $rowNo
            HostName   = $h
            IP         = $ip
            OS         = $os
            TechOwner  = $to
            Engineer   = $en
            SiteRaw    = $sr
            Remarks    = $rm
            Notes      = $nt
            Justification = $just
            PlanDate   = $plan
            StatusText = if ($st -ne '') { $st } else { '(blank)' }
            Bucket     = $bucket
            Date       = $date
        })
    }

    if ($justCount -gt 0) {
        $dq.Add("$justCount VM(s) have a justification text instead of a date in the patching-date column - treated as Pending and shown with their justification.")
        Write-Log "$justCount VM(s) with a justification instead of a date -> Pending." 'WARN'
    }
    # every pending VM gets a reason: Notes (issue) > text in a date column >
    # Remarks > planned patching date > "not started yet" within the window
    foreach ($rec in $records) {
        if ($rec.Bucket -notin @('Pending', 'Unknown')) { continue }
        $why = ''
        if     ($rec.Notes)         { $why = $rec.Notes }
        elseif ($rec.Justification) { $why = $rec.Justification }
        elseif ($rec.Remarks)       { $why = $rec.Remarks }
        elseif ($rec.PlanDate -is [datetime]) {
            $pd = $rec.PlanDate.ToString($DateFormat, $EnCulture)
            if ($OverallSummary) { $why = "Scheduled for $pd - not completed within the patching window" }
            else                 { $why = "Not started yet - scheduled for $pd" }
        }
        elseif ($OverallSummary) { $why = 'Not completed within the patching window - no note recorded in the sheet' }
        else                     { $why = 'Not started yet - planned within the remaining patching days' }
        $rec.Justification = $why
    }

    if ($blankRows -gt 0) { Write-Log "Skipped $blankRows blank row(s)." }
    if ($records.Count -eq 0) { throw "No data rows found after validation. Nothing to report." }

    # duplicate hostnames
    $dups = $records | Where-Object { $_.HostName -ne '(missing hostname)' } |
        Group-Object { $_.HostName.ToLowerInvariant() } | Where-Object { $_.Count -gt 1 }
    foreach ($d in $dups) { $dq.Add("Duplicate HostName '$($d.Group[0].HostName)' appears $($d.Count) times (rows $((($d.Group.RowNo) -join ', '))).") }

    Write-Log ("Valid server records: {0} (unique hosts: {1})" -f $records.Count, (($records.HostName | Sort-Object -Unique).Count)) 'OK'

    # ---- 5. group by site -----------------------------------
    if ($SiteName) {
        $ovr = Resolve-SiteName $SiteName
        $groups = @([pscustomobject]@{ Key = 'override'; Records = $records; DisplayName = $ovr })
        Write-Log "Site name overridden via -SiteName: '$SiteName' -> '$ovr'." 'WARN'
    }
    else {
        $siteGroups = @($records | Group-Object {
            $k = Get-NormalKey $_.SiteRaw
            if ($k) { $k } else { '__none__' }
        })
        $distinctNames = @($records | ForEach-Object { $_.SiteRaw } | Where-Object { $_ -ne '' } | Sort-Object -Unique)

        if ($siteGroups.Count -le 1 -or $CombineSites) {
            if ($distinctNames.Count -gt 1 -and $CombineSites) {
                $disp = 'MULTIPLE SITES'
                $dq.Add("Workbook contains $($distinctNames.Count) sites ($($distinctNames -join ', ')) - combined into one report by -CombineSites.")
            }
            elseif ($distinctNames.Count -eq 1) { $disp = $distinctNames[0] }
            elseif ($distinctNames.Count -gt 1) { $disp = 'MULTIPLE SITES' }
            else {
                $baseName = [System.IO.Path]::GetFileNameWithoutExtension($InputExcel)
                $codeHit  = $null
                foreach ($tok in ($baseName -split '[^A-Za-z0-9]+')) {
                    if ($tok -and $SiteNameMap.ContainsKey($tok.ToUpperInvariant())) { $codeHit = $SiteNameMap[$tok.ToUpperInvariant()]; break }
                }
                if ($codeHit) {
                    $disp = $codeHit
                }
                else {
                    $disp = 'SITE NAME NOT SPECIFIED'
                }
            }
            $groups = @([pscustomobject]@{ Key = 'all'; Records = $records; DisplayName = $disp })
        }
        else {
            Write-Log "Multiple sites detected ($($distinctNames -join ', ')) - generating one dashboard per site." 'WARN'
            $dq.Add("Workbook contains $($siteGroups.Count) sites - one dashboard generated per site.")
            $groups = foreach ($g in $siteGroups) {
                $nm = @($g.Group | ForEach-Object { $_.SiteRaw } | Where-Object { $_ -ne '' } | Select-Object -First 1)
                [pscustomobject]@{
                    Key         = $g.Name
                    Records     = $g.Group
                    DisplayName = if ($nm) { $nm[0] } else { 'SITE NAME NOT SPECIFIED' }
                }
            }
        }
    }

    # ---- 5b. corner logos ------------------------------------
    function Get-LogoSrc {
        param([string]$Path, [string]$Default)
        if (-not $Path) { return $Default }
        if (-not (Test-Path -LiteralPath $Path)) { Write-Log "Logo not found: $Path - using the built-in logo." 'WARN'; return $Default }
        $mime = switch ([System.IO.Path]::GetExtension($Path).ToLowerInvariant()) {
            '.svg' { 'image/svg+xml' } '.jpg' { 'image/jpeg' } '.jpeg' { 'image/jpeg' } '.gif' { 'image/gif' } '.webp' { 'image/webp' } default { 'image/png' } }
        return "data:$mime;base64," + [Convert]::ToBase64String([System.IO.File]::ReadAllBytes((Resolve-Path -LiteralPath $Path).Path))
    }
    $leftLogoSrc  = Get-LogoSrc $LeftLogo  $DefaultLeftLogo
    $rightLogoSrc = Get-LogoSrc $RightLogo $DefaultRightLogo

    # ---- 6. build a dashboard per group -------------------
    $generated = New-Object System.Collections.Generic.List[object]

    foreach ($grp in $groups) {
        $recs = @($grp.Records | ForEach-Object { $_ })
        $siteDisplay = $grp.DisplayName

        # engineers
        if ($EngineerName) {
            $engDisplay = $EngineerName
        } else {
            $engs = @($recs | ForEach-Object { $_.Engineer } | Where-Object { $_ -ne '' } |
                      ForEach-Object { $_.Trim() } | Sort-Object -Unique)
            if ($engs.Count -eq 0)      { $engDisplay = 'Not specified in workbook' ; $dq.Add("[$siteDisplay] No engineer / implementer value found.") }
            elseif ($engs.Count -eq 1)  { $engDisplay = $engs[0] }
            else                        { $engDisplay = ($engs -join ', ') ; Write-Log "[$siteDisplay] Multiple engineers: $engDisplay" }
        }

        # month
        if ($PatchingMonth) {
            $monthDisplay = $PatchingMonth
        } else {
            $monthDisplay = Get-MonthLabel ($recs | ForEach-Object { $_.Date })
            if (-not $monthDisplay) { $monthDisplay = Get-MonthLabelFromString ([System.IO.Path]::GetFileNameWithoutExtension($InputExcel)) }
            if (-not $monthDisplay) {
                $monthDisplay = (Get-Item -LiteralPath $InputExcel).LastWriteTime.ToString('MMMM yyyy')
                $dq.Add("[$siteDisplay] Patching month not found in data or file name - using workbook file date ($monthDisplay).")
            }
        }

        # ================================================================
        #  Funnel model: the in-scope VM set is fixed. Each patching day
        #  works whatever was NOT completed the day before. Excluded VMs
        #  are decided up front and stay constant in every calculation.
        # ================================================================
        $grandTotal    = $recs.Count
        $excludedRecs  = @($recs | Where-Object { $_.Bucket -eq 'Excluded' })
        $inScopeRecs   = @($recs | Where-Object { $_.Bucket -ne 'Excluded' })
        $excludedCount = $excludedRecs.Count
        $inScopeCount  = $inScopeRecs.Count

        $famOrder  = @('Windows', 'Linux', 'Other')
        $famCounts = foreach ($fam in $famOrder) {
            $n = @($recs | Where-Object { (Get-OsFamily $_.OS) -eq $fam }).Count
            if ($n -gt 0) { '{0} {1}' -f $fam, $n }
        }
        $famSummary = ($famCounts) -join '  &middot;  '
        $famExcl = @{}
        foreach ($fam in $famOrder) { $famExcl[$fam] = @($excludedRecs | Where-Object { (Get-OsFamily $_.OS) -eq $fam }).Count }

        # distinct completion dates among in-scope Completed VMs = the patching days
        $dayDates = @($inScopeRecs | Where-Object { $_.Bucket -eq 'Completed' -and $_.Date -is [datetime] } |
                      ForEach-Object { $_.Date.Date } | Sort-Object -Unique)
        $doneNoDate = @($inScopeRecs | Where-Object { $_.Bucket -eq 'Completed' -and -not ($_.Date -is [datetime]) })
        if ($doneNoDate.Count -gt 0) { $dq.Add("$($doneNoDate.Count) completed VM(s) have no patching date - counted on Day 1.") }
        $dayList = @($dayDates)
        if ($dayList.Count -eq 0) { $dayList = @($null) }   # single fallback day (no dates in sheet)

        $days = New-Object System.Collections.Generic.List[object]
        $dayIdx = 0
        foreach ($d in $dayList) {
            $dayIdx++
            $isFirst = ($dayIdx -eq 1)
            if ($d -is [datetime]) { $dayName = $d.ToString('dddd', $EnCulture); $dateText = $d.ToString($DateFormat, $EnCulture) }
            else                   { $dayName = ''; $dateText = $monthDisplay }

            # ---- per-OS blocks for this day ----
            $blocks = New-Object System.Collections.Generic.List[object]
            foreach ($fam in $famOrder) {
                $famIn = @($inScopeRecs | Where-Object { (Get-OsFamily $_.OS) -eq $fam })
                if ($famIn.Count -eq 0 -and $famExcl[$fam] -eq 0) { continue }
                $sd = Get-ScopeDay $famIn $famExcl[$fam] $d $isFirst $ComplianceThreshold
                $fOs = $famIn | ForEach-Object { if ($_.OS -ne '') { $_.OS } else { '(not specified)' } } |
                    Group-Object | Sort-Object Count -Descending |
                    ForEach-Object { [pscustomobject]@{ Name = $_.Name; Count = $_.Count } }
                if ($fOs.Count -gt 8) {
                    $fTop  = $fOs | Select-Object -First 7
                    $fRest = ($fOs | Select-Object -Skip 7 | Measure-Object -Property Count -Sum).Sum
                    $fOs   = @($fTop) + [pscustomobject]@{ Name = 'Other'; Count = $fRest }
                }
                $blocks.Add([pscustomobject]@{
                    Family = $fam
                    Total = $sd.Total; Completed = $sd.Completed; Failed = $sd.Failed; Pending = $sd.Pending
                    Unknown = 0; Excluded = $sd.Excluded
                    Compliance = $sd.Compliance; StatusText = $sd.StatusText; StatusClass = $sd.StatusClass
                    OsBreakdown  = @($fOs)
                    CompletedVMs = $sd.CompletedList
                    PendingVMs   = $sd.PendingList
                    ExcludedVMs  = @($excludedRecs | Where-Object { (Get-OsFamily $_.OS) -eq $fam } | Sort-Object HostName)
                    Exceptions   = $sd.FailedList
                })
            }

            # ---- day summary (Windows + Linux combined) ----
            $allSd = Get-ScopeDay $inScopeRecs $excludedCount $d $isFirst $ComplianceThreshold
            $daySum = @{ Total = $allSd.Total; Completed = $allSd.Completed; Failed = $allSd.Failed
                Pending = $allSd.Pending; Unknown = 0; Excluded = $excludedCount; InScope = $allSd.InScope
                Compliance = $allSd.Compliance; StatusText = $allSd.StatusText; StatusClass = $allSd.StatusClass }

            # ---- cumulative state at end of this day (whole campaign) ----
            $cumCompleted = $allSd.DoneByEnd
            $cumFailed    = @($inScopeRecs | Where-Object { $_.Bucket -eq 'Failed' }).Count
            $cumInScope   = $grandTotal - $excludedCount
            $cumPending   = $grandTotal - $cumCompleted - $cumFailed - $excludedCount
            if ($cumPending -lt 0) { $cumPending = 0 }
            $cumComp = if ($cumInScope -gt 0) { [math]::Round(100.0 * $cumCompleted / $cumInScope, 1) } else { 0 }
            $cl = Get-StatusLabel $cumInScope $cumFailed 0 $cumComp $ComplianceThreshold
            $cumSum = $null
            if ($dayIdx -ge 2) {
                $cumSum = @{ Total = $grandTotal; Completed = $cumCompleted; Failed = $cumFailed
                    Pending = $cumPending; Unknown = 0; Excluded = $excludedCount; InScope = $cumInScope
                    Compliance = $cumComp; StatusText = $cl[0]; StatusClass = $cl[1] }
            }

            $days.Add([pscustomobject]@{
                DayName = $dayName; DateText = $dateText
                Blocks  = $blocks.ToArray()
                DaySummary = $daySum
                DayNote = ("{0} in-scope VM(s) still open at the start of this day; {1} completed today, {2} still pending, {3} failed.  {4} VM(s) excluded as per management (fixed every day)." -f `
                            $daySum.Total, $daySum.Completed, $daySum.Pending, $daySum.Failed, $excludedCount)
                CumSummary = $cumSum
                CumNote = ("End of Day {0}: {1} of {2} in-scope VMs completed, {3} still pending, {4} failed, {5} excluded (fixed).  Completed rises and Pending falls each day." -f `
                            $dayIdx, $cumCompleted, $cumInScope, $cumPending, $cumFailed, $excludedCount)
            })

            Write-Log ("  Day {0} [{1}]  open={2} completedToday={3} pending={4} failed={5} excluded={6}  |  cum completed={7} cum pending={8}" -f `
                        $dayIdx, $dateText, $daySum.Total, $daySum.Completed, $daySum.Pending, $daySum.Failed, $excludedCount, $cumCompleted, $cumPending)
        }
        if ($days.Count -eq 0) { $dq.Add('No VMs to report.'); continue }

        # ---- month-end = final state of the campaign ----
        $meCompleted = @($inScopeRecs | Where-Object { $_.Bucket -eq 'Completed' }).Count
        $meFailed    = @($inScopeRecs | Where-Object { $_.Bucket -eq 'Failed'    }).Count
        $meInScope   = $grandTotal - $excludedCount
        $mePending   = $grandTotal - $meCompleted - $meFailed - $excludedCount
        if ($mePending -lt 0) { $mePending = 0 }
        $meComp = if ($meInScope -gt 0) { [math]::Round(100.0 * $meCompleted / $meInScope, 1) } else { 0 }
        $ml = Get-StatusLabel $meInScope $meFailed 0 $meComp $ComplianceThreshold
        $monthSummary = @{ Total = $grandTotal; Completed = $meCompleted; Failed = $meFailed
            Pending = $mePending; Unknown = 0; Excluded = $excludedCount; InScope = $meInScope
            Compliance = $meComp; StatusText = $ml[0]; StatusClass = $ml[1] }

        # keep these for the run-summary log line + returned object
        $total = $grandTotal; $completed = $meCompleted; $failed = $meFailed
        $pending = $mePending; $unknown = 0; $excluded = $excludedCount
        $compliance = $meComp; $sTxt = $ml[0]; $sCls = $ml[1]

        $ctx = @{
            Title           = 'Monthly Infrastructure Patching Executive Report'
            EngineerDisplay = $(if ($EngineerName) { $EngineerName } else { $ImplementedBy })
            MonthDisplay    = $monthDisplay
            CRNumber        = $CRNumber
            CRDescription   = $CRDescription
            CR2Number       = $CR2Number
            CR2Description  = $CR2Description
            Build           = $ScriptBuild
            GrandTotal      = $grandTotal
            Threshold       = $ComplianceThreshold
            Days            = $days.ToArray()
            OverallMode     = [bool]$OverallSummary
            LeftLogo        = $leftLogoSrc
            RightLogo       = $rightLogoSrc
            MonthSummary    = $monthSummary
            MonthNote       = ("$famSummary &nbsp;|&nbsp; {0} patching day(s) &nbsp;|&nbsp; {1} in-scope VMs, {2} excluded as per management (fixed in every calculation)." -f $days.Count, $meInScope, $excludedCount)
            DataQuality     = @($dq | Select-Object -Unique)
            Generated       = (Get-Date).ToString("$DateFormat HH:mm", $EnCulture)
            SourceFile      = [System.IO.Path]::GetFileName($InputExcel)
            Worksheet       = $chosenSheet
        }

        $html = Build-DashboardHtml -Ctx $ctx

        $monthSlug = New-Slug $monthDisplay ('Report-{0:yyyyMMdd}' -f (Get-Date))
        if ($siteDisplay -match 'NOT SPECIFIED|UNKNOWN SITE|MULTIPLE SITES') {
            $fileName = 'Monthly-Infrastructure-Patching-Executive-Report-{0}.html' -f $monthSlug
        } else {
            $fileName = '{0}-Monthly-Infrastructure-Patching-Executive-Report-{1}.html' -f (New-Slug $siteDisplay 'Site'), $monthSlug
        }
        $outFile   = Join-Path $OutputFolder $fileName

        [System.IO.File]::WriteAllText($outFile, $html, (New-Object System.Text.UTF8Encoding($false)))
        Write-Log "Dashboard written: $outFile" 'OK'
        Write-Log ("  Site='{0}'  Engineer='{1}'  Month='{2}'  Total={3} Completed={4} Failed={5} Pending={6} Unknown={7} Compliance={8}%  Status='{9}'" -f `
                    $siteDisplay, $engDisplay, $monthDisplay, $total, $completed, $failed, $pending, $unknown, $compliance, $sTxt)

        $pdfFile = $null
        if ($ExportPdf) {
            $pdfFile = [System.IO.Path]::ChangeExtension($outFile, '.pdf')
            $browser = $null
            $pfRoots = @($env:ProgramFiles, [Environment]::GetEnvironmentVariable('ProgramFiles(x86)'), $env:LOCALAPPDATA) |
                Where-Object { $_ }
            foreach ($root in $pfRoots) {
                foreach ($rel in @('Microsoft\Edge\Application\msedge.exe', 'Google\Chrome\Application\chrome.exe')) {
                    $cand = Join-Path $root $rel
                    if (Test-Path -LiteralPath $cand) { $browser = $cand; break }
                }
                if ($browser) { break }
            }
            if ($browser) {
                try {
                    $uri = ([System.Uri](Resolve-Path -LiteralPath $outFile).Path).AbsoluteUri
                    & $browser --headless=new --disable-gpu --no-pdf-header-footer "--print-to-pdf=$pdfFile" $uri 2>$null
                    Start-Sleep -Seconds 2
                    if (Test-Path -LiteralPath $pdfFile) { Write-Log "PDF written: $pdfFile" 'OK' }
                    else { Write-Log "PDF was not produced by $browser." 'WARN'; $pdfFile = $null }
                } catch { Write-Log "PDF export failed: $($_.Exception.Message)" 'WARN'; $pdfFile = $null }
            } else {
                Write-Log "No headless Edge/Chrome found - skipping PDF. Open the HTML and 'Print > Save as PDF'." 'WARN'
                $pdfFile = $null
            }
        }

        $generated.Add([pscustomobject]@{ Site = $siteDisplay; Html = $outFile; Pdf = $pdfFile; Compliance = $compliance; Status = $sTxt })
        if ($Open) { Invoke-Item -LiteralPath $outFile }
    }

    Write-Log "==== Completed. $($generated.Count) dashboard(s) generated. ===="
    Write-Host ''
    $generated | Format-Table Site, Compliance, Status, Html -AutoSize | Out-Host
    $generated  # return objects to the pipeline
}
catch {
    $script:ExitCode = 1
    Write-Log $_.Exception.Message 'ERROR'
    Write-Log ($_.ScriptStackTrace) 'ERROR'
    Write-Host ''
    Write-Host "FAILED: $($_.Exception.Message)" -ForegroundColor Red
}
finally {
    if ($script:LogFile) { Write-Host "Log file: $script:LogFile" -ForegroundColor DarkGray }
}

exit $script:ExitCode
