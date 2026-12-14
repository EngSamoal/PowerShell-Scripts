#Requires -Version 5.1
<#
.SYNOPSIS
    Converts a consolidated dashboard HTML file (VMware/Backup-Storage/Network health check) into
    a single PDF, using Microsoft Edge's built-in headless print-to-pdf - no extra software needed.

.DESCRIPTION
    These dashboards are single-page apps: every site's content exists in the same HTML file, but
    only the active tab is actually visible (CSS display:none on the rest). A plain print or a
    basic HTML-to-PDF tool would only capture whichever tab happened to be open and silently drop
    every other site. This script works around that by making a temporary, print-only copy of the
    HTML with a few CSS overrides injected before conversion:
      - Every .page section is forced visible (not just the currently active one), so all sites
        end up in the PDF, one after another.
      - The tab-selector circles (.tabs) are hidden - meaningless on paper.
      - Printed in landscape - the Overview cards need 420px+ width each, which only fits one per
        row in portrait and wastes most of the page; landscape fits two per row.
      - break-inside:avoid on each panel/card/tile so a single card/table is never split across a
        page boundary - that's what causes a panel to be shoved whole onto a new page leaving the
        previous one mostly blank.
      - Body's own bottom padding (meant for on-screen scrolling) is zeroed for print - left in,
        it was enough extra height to tip the very last page over into one extra blank page.
      - Chrome's own default print header/footer (URL, date, page number) is suppressed.
    None of this touches the real dashboard file - only a temp copy used for the conversion, which
    is deleted afterward. Verified against a real multi-site dashboard: landscape + these rules
    eliminated every blank/near-empty page a naive conversion produced.

    -Dense switches to a much more compact report layout instead: every font/padding/gap shrunk,
    the Overview cards packed 3-per-row and the per-site tiles/mini-stats shrunk to small chips
    instead of big colored boxes, printed in portrait. Same source data, same panels, nothing
    removed - just laid out far more tightly, the way a director-facing PDF report usually reads
    (dense and scannable) rather than a printed screenshot of the on-screen dashboard. On a real
    5-site dashboard this took it from 23 pages down to 7, with no loss of information and no
    blank/near-empty pages (confirmed by rendering both versions page-by-page).

.PARAMETER HtmlPath
    Path to the dashboard HTML file to convert (e.g. the Consolidate script's own output).
.PARAMETER PdfPath
    Where to write the PDF. Defaults to the same name/folder as the HTML, with a .pdf extension.
.PARAMETER Dense
    Use the compact, portrait, director-report-style layout instead of the default landscape
    "print the dashboard as-is" layout. Same data, far fewer pages.
.PARAMETER EdgePath
    Path to msedge.exe. Auto-detected from the usual install locations if omitted.

.EXAMPLE
    .\ConvertTo-DashboardPdf.ps1 -HtmlPath 'C:\temp\VMware_HealthCheck_Reports\VMware_HealthCheck_Dashboard_2026-12-14.html'

.EXAMPLE
    # Compact report-style PDF instead:
    .\ConvertTo-DashboardPdf.ps1 -HtmlPath 'C:\temp\VMware_HealthCheck_Reports\VMware_HealthCheck_Dashboard_2026-12-14.html' -Dense
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$HtmlPath,
    [string]$PdfPath = '',
    [switch]$Dense,
    [string]$EdgePath = ''
)

$ErrorActionPreference = 'Stop'

if (-not (Test-Path -LiteralPath $HtmlPath)) { throw "HTML file not found: $HtmlPath" }
$HtmlPath = (Resolve-Path -LiteralPath $HtmlPath).Path

if (-not $PdfPath) {
    $PdfPath = [System.IO.Path]::ChangeExtension($HtmlPath, 'pdf')
}

if (-not $EdgePath) {
    $candidates = @(
        "$env:ProgramFiles\Microsoft\Edge\Application\msedge.exe",
        "${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe",
        "$env:LocalAppData\Microsoft\Edge\Application\msedge.exe"
    )
    $EdgePath = $candidates | Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1
    if (-not $EdgePath) {
        throw "Could not find msedge.exe automatically in the usual install locations. Pass -EdgePath 'C:\path\to\msedge.exe' explicitly."
    }
}

Write-Host "Using Edge: $EdgePath" -ForegroundColor Cyan
Write-Host "Source HTML: $HtmlPath" -ForegroundColor Cyan
Write-Host "Output PDF:  $PdfPath" -ForegroundColor Cyan

# ---- Build a print-ready temp copy with visibility/print CSS injected -------------------------
$html = Get-Content -LiteralPath $HtmlPath -Raw

if ($Dense) {
    Write-Host "Layout: Dense (compact portrait report)" -ForegroundColor Cyan
    $printCss = @'
<style id="pdf-print-overrides">
  @page { size: A4 portrait; margin: 10mm; }
  .tabs { display: none !important; }
  .page { display: block !important; }
  @media print, screen {
    body { font-size: 11px !important; background:#fff !important; padding-bottom:0 !important; margin-bottom:0 !important; }
    h1 { font-size: 18px !important; margin: 4px 0 !important; }
    h2 { font-size: 14px !important; margin: 0 !important; }
    h3 { font-size: 13px !important; margin: 0 0 6px !important; }
    .subtitle { font-size: 11px !important; margin: 2px 0 10px !important; }

    .stat-row { gap: 6px !important; margin-bottom: 10px !important; grid-template-columns: repeat(4, 1fr) !important; }
    .stat { padding: 6px 8px !important; }
    .stat .num { font-size: 16px !important; }
    .stat .label { font-size: 9px !important; }

    .ov-grid { grid-template-columns: repeat(3, 1fr) !important; gap: 8px !important; }
    .ov-card { padding: 8px 10px !important; border-top-width: 3px !important; }
    .ov-card .ov-head { margin-bottom: 4px !important; }
    .ov-card table.metrics td { padding: 2px 0 !important; font-size: 10px !important; }
    .ov-link { font-size: 10px !important; }
    .badge { padding: 2px 8px !important; font-size: 10px !important; }
    .badge.big { padding: 3px 10px !important; font-size: 12px !important; }

    .tile-row { gap: 6px !important; }
    .tile { padding: 6px 8px !important; min-height: 0 !important; }
    .tile .num { font-size: 16px !important; }
    .tile .label { font-size: 9px !important; }

    .risk-row { gap: 6px !important; margin: 6px 0 !important; }
    .risk-row .risk { padding: 2px 8px !important; font-size: 10px !important; }
    .risk-row.big .risk { padding: 3px 10px !important; font-size: 11px !important; }

    .panel { padding: 8px 10px !important; margin-bottom: 8px !important; }
    .panel-grid { gap: 8px !important; }
    .mini-grid { gap: 6px !important; }
    .mini-stat { padding: 6px 8px !important; }
    .mini-stat .mi-val { font-size: 11px !important; }
    .mini-stat .mi-label { font-size: 8px !important; }

    .action-grid { grid-template-columns: repeat(3, 1fr) !important; gap: 6px !important; }
    .action-card { padding: 6px 8px !important; }
    .action-card .ac-title { font-size: 10px !important; }
    .action-card .ac-sub, .action-card .ac-notes { font-size: 9px !important; }

    table.metrics td, table.wide td, table.wide th { padding: 3px 4px !important; font-size: 10px !important; }
    .backup-card { padding: 6px 8px !important; }
    .backup-flag { margin: 6px -10px -8px -10px !important; padding: 5px 0 !important; font-size: 10px !important; }
    .site-hero { padding: 6px 0 !important; }
    .cap-detail { font-size: 9px !important; }

    .panel, .ov-card, .tile, .mini-stat, .backup-card, .sec-card, .action-card, .risk-panel,
    .nodata-panel, .site-hero {
      break-inside: avoid; page-break-inside: avoid;
    }
  }
</style>
'@
} else {
    Write-Host "Layout: Standard (landscape, dashboard as-is)" -ForegroundColor Cyan
    $printCss = @'
<style id="pdf-print-overrides">
  @page { size: A4 landscape; margin: 10mm; }
  .tabs { display: none !important; }
  .page { display: block !important; }
  @media print {
    body { background: #fff !important; padding-bottom: 0 !important; margin-bottom: 0 !important; }
    .panel, .ov-card, .tile, .mini-stat, .backup-card, .sec-card, .action-card, .risk-panel,
    .nodata-panel, .site-hero {
      break-inside: avoid; page-break-inside: avoid;
    }
  }
</style>
'@
}

if ($html -notmatch '</head>') {
    throw "Could not find a </head> tag in this file - is '$HtmlPath' really one of the dashboard HTML files?"
}
$html = $html -replace '</head>', ($printCss + '</head>')

$tempHtml = Join-Path $env:TEMP "dashboard_pdf_source_$([guid]::NewGuid().ToString('N')).html"
$html | Out-File -LiteralPath $tempHtml -Encoding UTF8

try {
    Write-Host "Rendering PDF via headless Edge (this can take a few seconds for a large dashboard)..." -ForegroundColor Cyan

    # file:// URLs don't tolerate literal spaces - encode them, same as a browser would.
    $fileUrl = 'file:///' + ($tempHtml -replace '\\', '/' -replace ' ', '%20')

    $argString = '--headless=new --disable-gpu --no-pdf-header-footer ' +
        "--print-to-pdf=`"$PdfPath`" `"$fileUrl`""

    $proc = Start-Process -FilePath $EdgePath -ArgumentList $argString -NoNewWindow -PassThru -Wait
    if ($proc.ExitCode -ne 0) {
        throw "msedge.exe exited with code $($proc.ExitCode) - the PDF may not have been created."
    }
    if (-not (Test-Path -LiteralPath $PdfPath)) {
        throw "msedge.exe returned successfully but no PDF was found at '$PdfPath'."
    }
    $sizeKb = [Math]::Round((Get-Item -LiteralPath $PdfPath).Length / 1KB, 0)
    Write-Host "PDF written: $PdfPath ($sizeKb KB)" -ForegroundColor Green
} finally {
    Remove-Item -LiteralPath $tempHtml -Force -ErrorAction SilentlyContinue
}
