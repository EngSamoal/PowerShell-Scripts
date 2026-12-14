<#
.SYNOPSIS
    Converts the HTML dashboard made by Generate-PatchingDashboard.ps1 to PDF.

.DESCRIPTION
    Keeps the dashboard's look (colours, 6 KPI cards in one row, donut beside the
    VM list) and lays it out for A4 so there are no empty or nearly empty pages:
      * content flows continuously - a new day does not force a new page
      * long VM lists are printed in full, in several columns, header repeated
      * headings stay with their content; cards and table rows are never cut
      * the scale is fine-tuned so the last page is not left almost empty

    The HTML file is never changed (a temporary copy is used). Runs offline, using
    Microsoft Edge or Google Chrome. No modules needed.

.PARAMETER InputHtml
    HTML file, wildcard, or folder (every *Patching*Report*.html in it).

.PARAMETER OutputFolder
    Optional. Default: next to each HTML file.

.PARAMETER Dense
    Same layout and format with tighter spacing and a smaller donut = fewer pages.
    Pending VMs without a justification are listed by name, several per row.

.PARAMETER Landscape
    A4 landscape instead of portrait.

.PARAMETER Open
    Open each PDF when finished.

.EXAMPLE
    .\Convert-PatchingHtmlToPdf.ps1 -InputHtml "C:\Patching\PatchingReports\Report.html" -Dense -Open

.EXAMPLE
    .\Convert-PatchingHtmlToPdf.ps1 -InputHtml "C:\Patching\PatchingReports" -Dense
#>

#Requires -Version 5.1
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true, Position = 0)]
    [ValidateNotNullOrEmpty()]
    [string]$InputHtml,

    [string]$OutputFolder,
    [switch]$Dense,
    [switch]$Landscape,
    [switch]$Open
)

$ErrorActionPreference = 'Stop'

# ---------------------------------------------------------------- print styles
$PrintCss = @'
  @page{size:A4 __ORIENT__;margin:9mm 9mm 12mm 9mm;
        @bottom-right{content:"Page " counter(page) " of " counter(pages);font:8pt "Segoe UI",Arial,sans-serif;color:#6B7683;}}
  *{-webkit-print-color-adjust:exact!important;print-color-adjust:exact!important;}
  html,body{background:#fff!important;margin:0!important;padding:0!important;}
  .wrap{width:__WIDTH__px!important;max-width:none!important;margin:0!important;padding:0!important;zoom:__ZOOM__;}
  header.hero,.kpi-card,.panel,.day-banner{box-shadow:none!important;}

  /* keep the desktop alignment (the report's narrow-screen rules must not apply) */
  .report-h1{font-size:31px!important;white-space:nowrap;}
  .kpi{grid-template-columns:repeat(6,1fr)!important;}
  .so-grid{grid-template-columns:330px minmax(0,1fr)!important;}
  .os-row{grid-template-columns:230px 1fr 46px!important;}

  /* page flow */
  .day-banner,.day-banner:not(:first-of-type){break-before:auto!important;page-break-before:auto!important;}
  header.hero,.day-banner,.kpi,.kpi-card,.so-grid,.os-row,.na-box,.all-clear,.sum-row,.summary,footer,tr
      {break-inside:avoid!important;page-break-inside:avoid!important;}
  header.hero,.day-banner,.os-band,h2,.mini-cap{break-after:avoid!important;page-break-after:avoid!important;}
  .panel{break-inside:avoid!important;page-break-inside:avoid!important;}
  .panel.can-split{break-inside:auto!important;page-break-inside:auto!important;
      -webkit-box-decoration-break:clone;box-decoration-break:clone;}
  thead{display:table-header-group;}
  .scroll-wrap{max-height:none!important;overflow:visible!important;}
  .lst th{position:static!important;}
  .lst,.ex-table{border-collapse:separate!important;border-spacing:0!important;}
  .lst td{overflow-wrap:anywhere;}
  .lst th.gap,.lst td.gap{border-left:2px solid #D5DDE7;}
  .can-split .scroll-wrap{border-left:0!important;border-right:0!important;border-bottom:0!important;border-radius:0!important;}
  .more-done{margin-top:16px;}
  .kpi-status{font-size:16px!important;}
  footer{margin-top:14px!important;}
'@

# -Dense: same design, less white space (list text stays the same size)
$DenseCss = @'
  header.hero{padding:16px 24px!important;border-radius:10px!important;}
  .report-h1{font-size:27px!important;}
  .engineer,.report-month{font-size:16px!important;margin-top:4px!important;}
  .cr-line{font-size:15px!important;margin-top:3px!important;}
  .day-banner{padding:9px 20px!important;margin:16px 0 4px!important;border-radius:9px!important;}
  .day-name{font-size:11px!important;} .day-date{font-size:22px!important;margin-top:0!important;}
  .os-band{font-size:19px!important;margin:12px 0 2px!important;padding-bottom:4px!important;}
  .kpi{gap:9px!important;margin:8px 0 6px!important;}
  .kpi-card{padding:11px 11px 8px!important;border-radius:9px!important;}
  .kpi-label{font-size:11px!important;} .kpi-sub{font-size:10px!important;margin-top:2px!important;}
  .kpi-value{font-size:25px!important;margin-top:2px!important;line-height:1.2!important;}
  .kpi-status{font-size:13.5px!important;margin-top:7px!important;white-space:nowrap;}
  .panel{padding:10px 14px!important;margin-top:9px!important;border-radius:9px!important;}
  h2{font-size:13px!important;margin-bottom:8px!important;}
  .so-grid{grid-template-columns:230px minmax(0,1fr)!important;gap:18px!important;}
  .donut-box svg{width:180px!important;height:180px!important;}
  .legend{gap:4px 12px!important;margin-top:8px!important;font-size:12px!important;}
  .mini-cap{font-size:11px!important;margin-bottom:5px!important;}
  .lst th{padding:4px 8px!important;} .lst td{padding:2px 8px!important;}
  .ex-table th,.ex-table td{padding:4px 9px!important;font-size:12px!important;}
  .os-row{margin-bottom:4px!important;font-size:12px!important;} .os-bar{height:11px!important;}
  .na-box,.all-clear{padding:7px!important;font-size:13px!important;}
  .summary{padding:13px 18px!important;} .summary h2{font-size:15px!important;margin-bottom:10px!important;}
  .sum-row{gap:10px 44px!important;} .sum{gap:1px!important;} .sum span{font-size:11px!important;}
  .sum b{font-size:30px!important;} .sum b.bad,.sum b.good,.sum b.warn{font-size:21px!important;}
  .sum-note{font-size:12px!important;margin-top:9px!important;}
  .more-done{margin-top:9px!important;}
  footer{margin-top:9px!important;font-size:11px!important;} footer p{margin-top:5px!important;}
'@

# ---------------------------------------------------------------- list layout
# Puts VM lists into as many side-by-side columns as really fit, and moves rows
# that do not fit beside the donut to a full-width list under it.
$LayoutJs = @'
(function () {
  var DENSE = __DENSE__;
  function build(table, rows, sets) {
    var t = document.createElement('table');
    t.className = table.className;
    var head = table.tHead.rows[0], per = head.cells.length;
    var th = t.createTHead().insertRow(), tb = t.createTBody(), i, s, c, cell;
    for (s = 0; s < sets; s++) for (c = 0; c < per; c++) {
      cell = head.cells[c].cloneNode(true);
      if (s && !c) cell.classList.add('gap');
      th.appendChild(cell);
    }
    for (i = 0; i < rows.length; i += sets) {
      var tr = tb.insertRow();
      for (s = 0; s < sets; s++) for (c = 0; c < per; c++) {
        cell = rows[i + s] ? rows[i + s].cells[c].cloneNode(true) : document.createElement('td');
        if (s && !c) cell.classList.add('gap');
        tr.appendChild(cell);
      }
    }
    return t;
  }
  // most column sets (max 5) that fit the box without wrapping
  function best(table, rows, box, max) {
    var room = box.clientWidth;
    for (var n = Math.min(max || 5, rows.length); n > 1; n--) {
      var t = build(table, rows, n);
      t.style.cssText = 'position:absolute;visibility:hidden;width:auto;white-space:nowrap';
      box.appendChild(t);
      var w = t.offsetWidth;
      box.removeChild(t);
      if (w <= room) return n;
    }
    return 1;
  }
  [].slice.call(document.querySelectorAll('.panel')).forEach(function (panel) {
    var table = panel.querySelector('table.lst');
    if (table && table.tHead && table.tBodies.length) {
      var box = table.parentNode, rows = [].slice.call(table.tBodies[0].rows);
      var donut = panel.querySelector('.donut-box');
      var noText = function (r) {
        var j = r.querySelector('td.just');
        return !j || /^[\s\u2013-]*$/.test(j.textContent);
      };
      var blank = rows.filter(noText), hasText = blank.length < rows.length;
      var sets = !hasText ? best(table, rows, box) : (DENSE ? best(table, rows, box, 2) : 1);
      if (donut) {
        var rowH = rows[0].offsetHeight || 24;
        var fit = Math.max(4, Math.floor((donut.offsetHeight - 60) / rowH)) * sets;
        if (rows.length <= fit + 2 * sets) fit = rows.length;
        box.replaceChild(build(table, rows.slice(0, fit), sets), table);
        var rest = rows.slice(fit);
        if (rest.length) {
          var more = document.createElement('div');
          more.className = 'more-done';
          more.innerHTML = '<p class="mini-cap">Completed VMs (continued)</p><div class="scroll-wrap"></div>';
          panel.appendChild(more);
          var mbox = more.lastChild;
          mbox.appendChild(build(table, rest, best(table, rest, mbox)));
          panel.classList.add('can-split');
        }
      } else if (DENSE && hasText && blank.length > 6) {
        // VMs with a justification first, then the others as a compact name list
        var told = rows.filter(function (r) { return !noText(r); });
        box.replaceChild(build(table, told, best(table, told, box, 2)), table);
        var names = document.createElement('table');
        names.className = table.className;
        names.createTHead().appendChild(table.tHead.rows[0].cloneNode(true)).deleteCell(1);
        var nameRows = blank.map(function (r) { var c = r.cloneNode(true); c.deleteCell(1); return c; });
        var part = document.createElement('div');
        part.className = 'more-done';
        part.innerHTML = '<p class="mini-cap">No justification recorded (' + blank.length + ')</p><div class="scroll-wrap"></div>';
        panel.appendChild(part);
        part.lastChild.appendChild(build(names, nameRows, best(names, nameRows, part.lastChild)));
        panel.classList.add('can-split');
      } else {
        box.replaceChild(build(table, rows, sets), table);
      }
    }
    var longest = 0;
    [].slice.call(panel.querySelectorAll('.lst,.ex-table')).forEach(function (t) { longest = Math.max(longest, t.rows.length); });
    if (longest > 10) panel.classList.add('can-split');
  });
})();
'@

# ---------------------------------------------------------------- helpers
function Find-Browser {
    $roots = @(${env:ProgramFiles(x86)}, $env:ProgramFiles, $env:LOCALAPPDATA) | Where-Object { $_ }
    foreach ($rel in 'Microsoft\Edge\Application\msedge.exe', 'Google\Chrome\Application\chrome.exe') {
        foreach ($root in $roots) {
            $exe = Join-Path $root $rel
            if (Test-Path -LiteralPath $exe) { return $exe }
        }
    }
    throw 'Microsoft Edge or Google Chrome was not found on this computer.'
}

# Renders once at the given scale and returns the number of PDF pages.
function Invoke-Render {
    param([string]$Html, [double]$Zoom, [string]$PdfPath)
    $inv    = [System.Globalization.CultureInfo]::InvariantCulture
    $paper  = if ($Landscape) { 297 } else { 210 }
    $orient = if ($Landscape) { 'landscape' } else { 'portrait' }
    $width  = [math]::Floor((($paper - 18) / 25.4 * 96) / $Zoom)
    $css = $PrintCss
    if ($Dense) { $css += "`n" + $DenseCss }
    $css = $css.Replace('__ORIENT__', $orient).Replace('__WIDTH__', $width.ToString($inv)).Replace('__ZOOM__', $Zoom.ToString('0.####', $inv))

    $js   = $LayoutJs.Replace('__DENSE__', $(if ($Dense) { 'true' } else { 'false' }))
    $at   = $Html.LastIndexOf('</body>', [System.StringComparison]::OrdinalIgnoreCase)
    $page = $Html.Insert($at, "<style>`n$css`n</style>`n<script>`n$js`n</script>`n")
    $tmpHtml = Join-Path $work 'page.html'
    [System.IO.File]::WriteAllText($tmpHtml, $page, (New-Object System.Text.UTF8Encoding($false)))
    if (Test-Path -LiteralPath $PdfPath) { Remove-Item -LiteralPath $PdfPath -Force }

    $browserArgs = @('--headless=new', '--disable-gpu', '--no-first-run', '--no-default-browser-check',
        '--disable-extensions', "--user-data-dir=`"$(Join-Path $work 'profile')`"", '--window-size=1600,1200',
        '--no-pdf-header-footer', "--print-to-pdf=`"$PdfPath`"", ([System.Uri]$tmpHtml).AbsoluteUri)
    $proc = Start-Process -FilePath $browser -ArgumentList $browserArgs -PassThru -WindowStyle Hidden
    if (-not $proc.WaitForExit(90000)) {
        try { $proc.Kill() } catch { }
        throw 'The browser did not finish within 90 seconds.'
    }
    # the launcher can return slightly before the file is complete
    for ($i = 0; $i -lt 60; $i++) {
        if (Test-Path -LiteralPath $PdfPath) {
            try {
                $txt = [System.Text.Encoding]::GetEncoding(28591).GetString([System.IO.File]::ReadAllBytes($PdfPath))
                if ($txt.TrimEnd().EndsWith('%%EOF')) {
                    $n = [regex]::Matches($txt, '/Type\s*/Page(?![a-zA-Z])').Count
                    if ($n -gt 0) { return $n }
                    throw [System.InvalidOperationException]'Could not read the page count of the PDF.'
                }
            } catch [System.IO.IOException] { }
        }
        Start-Sleep -Milliseconds 250
    }
    throw 'The browser did not produce a PDF.'
}

# ---------------------------------------------------------------- main
$work = Join-Path ([System.IO.Path]::GetTempPath()) ('PatchPdf_' + [guid]::NewGuid().ToString('N'))
$failedCount = 0
try {
    $browser = Find-Browser

    if (Test-Path -LiteralPath $InputHtml -PathType Container) {
        $files = @(Get-ChildItem -LiteralPath $InputHtml -File | Where-Object { $_.Name -like '*Patching*Report*.html' })
    } elseif (Test-Path -LiteralPath $InputHtml -PathType Leaf) {
        $files = @(Get-Item -LiteralPath $InputHtml)
    } else {
        $files = @(Get-ChildItem -Path $InputHtml -File -ErrorAction SilentlyContinue | Where-Object { $_.Extension -in '.html', '.htm' })
    }
    if ($files.Count -eq 0) { throw "No dashboard HTML found: $InputHtml" }

    if ($OutputFolder) {
        $OutputFolder = (New-Item -ItemType Directory -Path $OutputFolder -Force).FullName
    }
    New-Item -ItemType Directory -Path $work -Force | Out-Null
    $tryPdf  = Join-Path $work 'try.pdf'
    $bestPdf = Join-Path $work 'best.pdf'

    foreach ($f in $files) {
        try {
            Write-Host "Converting $($f.Name) ..." -ForegroundColor Cyan
            $html = [System.IO.File]::ReadAllText($f.FullName, [System.Text.Encoding]::UTF8)
            if ($html -notmatch 'class="wrap"' -or $html -notmatch '</body>') {
                throw 'This is not a Generate-PatchingDashboard.ps1 report.'
            }

            $base  = if ($Landscape) { 0.94 } else { 0.72 }
            $pages = Invoke-Render $html $base $tryPdf
            Copy-Item -LiteralPath $tryPdf -Destination $bestPdf -Force

            # 1) a little smaller: does the short last page disappear?
            $saved = $false
            if ($pages -gt 1) {
                foreach ($k in 0.97, 0.94, 0.91) {
                    $n = Invoke-Render $html ($base * $k) $tryPdf
                    if ($n -lt $pages) {
                        $pages = $n; $saved = $true
                        Copy-Item -LiteralPath $tryPdf -Destination $bestPdf -Force
                        break
                    }
                }
            }
            # 2) otherwise a little larger: fill the last page, same page count
            if (-not $saved) {
                foreach ($k in 1.12, 1.08, 1.04) {
                    $n = Invoke-Render $html ($base * $k) $tryPdf
                    if ($n -le $pages) {
                        $pages = $n
                        Copy-Item -LiteralPath $tryPdf -Destination $bestPdf -Force
                        break
                    }
                }
            }

            $folder = if ($OutputFolder) { $OutputFolder } else { $f.DirectoryName }
            $pdf = Join-Path $folder ($f.BaseName + '.pdf')
            try { Copy-Item -LiteralPath $bestPdf -Destination $pdf -Force }
            catch { throw "Cannot write '$pdf'. Close it if it is open in a viewer, then run again." }

            Write-Host "  PDF written ($pages page(s)): $pdf" -ForegroundColor Green
            [pscustomobject]@{ Html = $f.FullName; Pdf = $pdf; Pages = $pages; Dense = [bool]$Dense }
            if ($Open) { Invoke-Item -LiteralPath $pdf }
        } catch {
            $failedCount++
            Write-Host "  FAILED: $($_.Exception.Message)" -ForegroundColor Red
        }
    }
}
catch {
    $failedCount++
    Write-Host "FAILED: $($_.Exception.Message)" -ForegroundColor Red
}
finally {
    if (Test-Path -LiteralPath $work) {
        Start-Sleep -Milliseconds 500
        Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue
    }
}

if ($failedCount -gt 0) { exit 1 }
