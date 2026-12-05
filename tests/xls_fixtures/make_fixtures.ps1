# Builds the made-up workbooks the .xls reader tests read: formulas.xlsx and formulas.xls (and
# formulas5.xls, in the Excel 5.0/95 format, if this Excel can still save it). Run from this folder
# with Excel installed:  powershell -File make_fixtures.ps1
# It uses its own Excel instance and quits only that one.
param([string]$Out = $PSScriptRoot)

$ErrorActionPreference = 'Stop'
$lines = @()
foreach ($f in 'formulas.txt', 'functions.txt') {
    $lines += Get-Content (Join-Path $PSScriptRoot $f) -Encoding UTF8 | Where-Object { $_ -match '^=' }
}

$x = New-Object -ComObject Excel.Application
$x.Visible = $false
$x.DisplayAlerts = $false
$excelPid = 0
try {
    $sig = '[DllImport("user32.dll")] public static extern int GetWindowThreadProcessId(IntPtr hWnd, out int pid);'
    $t = Add-Type -MemberDefinition $sig -Name W -Namespace N -PassThru
    $p = 0
    [void]$t::GetWindowThreadProcessId([IntPtr]$x.Hwnd, [ref]$p)
    $excelPid = $p
    Write-Host "Excel pid $excelPid"

    $wb = $x.Workbooks.Add()
    while ($wb.Worksheets.Count -lt 7) { [void]$wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)) }
    $names = 'Data', 'My Sheet', "O'Brien", '2024', 'Sheet.v2', 'A1', 'Calc'
    for ($i = 0; $i -lt 7; $i++) { $wb.Worksheets.Item($i + 1).Name = $names[$i] }
    $data = $wb.Worksheets.Item('Data')
    $calc = $wb.Worksheets.Item('Calc')

    # Made-up inputs.
    for ($r = 1; $r -le 9; $r++) {
        $data.Cells.Item($r, 1).Value2 = $r * 3
        $data.Cells.Item($r, 2).Formula = "=$r+0.5"
        $data.Cells.Item($r, 3).Value2 = "item $r"
    }
    $data.Range('D1').Formula = '0.15'
    foreach ($n in 'My Sheet', "O'Brien", '2024', 'Sheet.v2', 'A1') {
        $s = $wb.Worksheets.Item($n)
        for ($r = 1; $r -le 9; $r++) { for ($c = 1; $c -le 3; $c++) { $s.Cells.Item($r, $c).Value2 = $r * $c } }
    }

    # Names: workbook-wide, local to Calc, local to Data, a constant and an expression.
    [void]$wb.Names.Add('TaxRate', '=Data!$D$1')
    [void]$wb.Names.Add('Const1', '=15')
    [void]$wb.Names.Add('Expr1', '=Data!$A$1*2')
    [void]$wb.Names.Add('Rng', '=Data!$A$1:$B$5')
    [void]$wb.Names.Add('Hidden1', '=Data!$A$2')
    $wb.Names.Item('Hidden1').Visible = $false
    [void]$calc.Names.Add('Local1', '=Calc!$A$1')
    [void]$data.Names.Add('LocalOnData', '=Data!$B$3')
    [void]$wb.Names.Add('OtherSheet', "='My Sheet'!`$A`$1:`$C`$3")

    $row = 1
    foreach ($f in $lines) {
        try { $calc.Cells.Item($row, 1).Formula = $f }
        catch { Write-Host "REJECTED row ${row}: $f" }
        $row++
    }

    # Formulas filled down (Excel stores these as shared formulas) and array formulas.
    $calc.Range('C1:C12').Formula = '=Data!A1*2+$D$1'
    $calc.Range('D1:F6').Formula = '=Data!A1+Data!$B1+Data!A$1'
    $calc.Range('H1').FormulaArray = '=SUM(Data!A1:A3*Data!B1:B3)'
    $calc.Range('I1:I3').FormulaArray = '=Data!A1:A3*2'
    $calc.Range('J1:K2').FormulaArray = '=Data!A1:B2+1'

    # Print area, print titles and an auto-filter: Excel's own names.
    $calc.PageSetup.PrintArea = '$A$1:$C$10'
    $calc.PageSetup.PrintTitleRows = '$1:$1'
    $calc.PageSetup.PrintTitleColumns = '$A:$A'
    $data.Range('A1:C9').AutoFilter() | Out-Null

    # Another workbook: an external reference is [1]Sheet1!A1 in an .xlsx.
    $linked = $x.Workbooks.Add()
    while ($linked.Worksheets.Count -lt 2) { [void]$linked.Worksheets.Add([Type]::Missing, $linked.Worksheets.Item($linked.Worksheets.Count)) }
    $linked.Worksheets.Item(2).Name = "Other sheet"
    $linkDir = Join-Path $env:PUBLIC 'xlsfx'
    [void](New-Item -ItemType Directory -Force $linkDir)
    $linkedPath = Join-Path $linkDir "linked-temp.xlsx"
    $linked.SaveAs($linkedPath, 51)
    $link = "'{0}\[linked-temp.xlsx]{1}'"
    $calc.Range('L1').Formula = "=" + ($link -f $linkDir, 'Sheet1') + '!$A$1'
    $calc.Range('L2').Formula = "=SUM(" + ($link -f $linkDir, 'Sheet1') + '!$A$1:$B$2)'
    $calc.Range('L3').Formula = "=" + ($link -f $linkDir, 'Other sheet') + '!A1+Data!A1'
    $linked.Close($false)
    Remove-Item $linkedPath -ErrorAction SilentlyContinue
    Remove-Item $linkDir -ErrorAction SilentlyContinue

    $wb.Application.Calculate()
    $wb.SaveAs((Join-Path $Out 'formulas.xlsx'), 51)
    $wb.SaveAs((Join-Path $Out 'formulas.xls'), 56)
    try {
        $wb.SaveAs((Join-Path $Out 'formulas5.xls'), 39)
        Write-Host 'saved BIFF5'
    } catch { Write-Host "BIFF5 save refused: $($_.Exception.Message)" }
    $wb.Close($false)
}
finally {
    $x.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($x)
    Start-Sleep -Milliseconds 800
    if ($excelPid -gt 0 -and (Get-Process -Id $excelPid -ErrorAction SilentlyContinue)) {
        Write-Host "Excel $excelPid lingered; stopping that one only"
        Stop-Process -Id $excelPid -Force
    }
}
