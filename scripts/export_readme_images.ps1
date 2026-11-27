# Export the README images in docs/img/ from the saved workbook and the PDF reports.
# Works on a disposable copy opened read-only with macros disabled: no VBA runs, nothing is
# recalculated and the shipped workbook is never modified. Every image shows saved outputs.
# Needs Excel Desktop for Windows and Python 3 with PyMuPDF and Pillow (pip install pymupdf pillow).
[CmdletBinding()]
param()
$ErrorActionPreference = 'Stop'
$base = Split-Path $PSScriptRoot -Parent
$work = Join-Path ([IO.Path]::GetTempPath()) ('FinImages_' + [guid]::NewGuid().ToString('N'))
[void](New-Item -ItemType Directory $work)
$copy = Join-Path $work 'FinAutomate.xlsm'
Copy-Item -LiteralPath (Join-Path $base 'FinAutomate.xlsm') -Destination $copy

function Export-View($sheet, $range, $name, [string[]]$hideColumns = @(), [int[]]$hideRows = @(), [bool]$grid = $false, [string[]]$autofit = @()) {
    $s = $w.Sheets($sheet)
    foreach ($c in $autofit) { [void]$s.Range("$($c):$($c)").EntireColumn.AutoFit() }
    foreach ($c in $hideColumns) { $s.Range("$($c):$($c)").EntireColumn.Hidden = $true }
    foreach ($r in $hideRows) { $s.Rows($r).Hidden = $true }
    $p = $s.PageSetup
    $p.PrintArea = $range
    $p.Orientation = 2
    $p.Zoom = $false; $p.FitToPagesWide = 1; $p.FitToPagesTall = 1
    $p.LeftMargin = $x.InchesToPoints(0.2); $p.RightMargin = $x.InchesToPoints(0.2)
    $p.TopMargin = $x.InchesToPoints(0.2); $p.BottomMargin = $x.InchesToPoints(0.2)
    $p.HeaderMargin = 0; $p.FooterMargin = 0
    $p.LeftHeader = ''; $p.CenterHeader = ''; $p.RightHeader = ''
    $p.LeftFooter = ''; $p.CenterFooter = ''; $p.RightFooter = ''
    $p.PrintGridlines = $grid; $p.PrintHeadings = $false
    $s.ExportAsFixedFormat(0, (Join-Path $work "$name.pdf"), 0, $true, $false)
    Write-Host "  $sheet!$range -> $name"
}

$x = $null; $w = $null
try {
    $x = New-Object -ComObject Excel.Application
    $x.DisplayAlerts = $false; $x.EnableEvents = $false; $x.Visible = $false
    $x.AutomationSecurity = 3   # msoAutomationSecurityForceDisable: macros stay off
    $w = $x.Workbooks.Open($copy, 0, $true)
    $x.Calculation = -4135      # manual: show the values saved in the workbook

    Export-View 'Valuation_Summary' 'A13:H27' 'football-field'
    Export-View 'DCF' 'A1:H32' 'dcf'
    Export-View 'Trading_Comps' 'A1:H20' 'trading-comps'
    Export-View 'LTM_Reconciliation' 'A1:M9' 'ltm-reconciliation' -grid $true -hideColumns @('D')
    Export-View 'Quality_Control' 'A1:F17' 'quality-control' -grid $true
    # Dated-ledger exceptions: keep the header and the three quarantined records.
    Export-View 'Record_Lineage' 'A1:V62' 'quarantine' -grid $true `
        -hideColumns @('A','B','C','D','E','F','G','M','N','T','U','V') -hideRows (2..59) -autofit @('R','S')
    # Annual workflow: every imported filing with its validation outcome and notes.
    Export-View 'Clean_Data' 'A1:AQ22' 'annual-validation' -grid $true `
        -hideColumns @('B','D','F','H','I','J','K','M','N','O','P','Q','R','S','T','U','V','W','X','Y','Z','AA','AB','AC','AD','AE','AF','AG','AH','AI','AK','AN','AO','AP','AQ') -autofit @('AM')
    $w.Close($false); $w = $null
} finally {
    if ($w) { $w.Close($false) }
    if ($x) { $x.Quit(); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($x) }
}

python (Join-Path $PSScriptRoot 'render_readme_images.py') $work
if ($LASTEXITCODE) { throw 'Rendering failed' }
Remove-Item -LiteralPath $work -Recurse -Force
