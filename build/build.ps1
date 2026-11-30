<#
.SYNOPSIS
    Builds dist\xlsx-downgrade.xlsm from the VBA modules in src\, optionally runs the tests.

.DESCRIPTION
    Needs Excel and the setting "Trust access to the VBA project object model"
    (File > Options > Trust Center > Trust Center Settings > Macro Settings).
    With -EnableVbaAccess the script switches that setting on for the duration
    of the build and restores it afterwards.

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File build\build.ps1 -Test -EnableVbaAccess
#>
param(
    [switch]$Test,
    [switch]$EnableVbaAccess
)

$ErrorActionPreference = 'Stop'

# Text replacement inside the worksheet XML of an .xlsx (used to create formulas
# that Excel 2016 refuses to enter, exactly as Excel 365 would store them).
function Set-FormulaTextInPackage([string]$Path, [string]$Find, [string]$Replace) {
    Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
    $zip = [IO.Compression.ZipFile]::Open($Path, 'Update')
    try {
        foreach ($entry in @($zip.Entries | Where-Object { $_.FullName -like 'xl/worksheets/*.xml' })) {
            $reader = New-Object IO.StreamReader($entry.Open())
            $xml = $reader.ReadToEnd(); $reader.Close()
            if ($xml.Contains($Find)) {
                $name = $entry.FullName
                $entry.Delete()
                $writer = New-Object IO.StreamWriter($zip.CreateEntry($name).Open(), (New-Object Text.UTF8Encoding($false)))
                $writer.Write($xml.Replace($Find, $Replace)); $writer.Close()
            }
        }
    } finally { $zip.Dispose() }
}
$root    = Split-Path -Parent $PSScriptRoot
$srcDir  = Join-Path $root 'src'
$distDir = Join-Path $root 'dist'
$outFile = Join-Path $distDir 'xlsx-downgrade.xlsm'
$macroWb = "'xlsx-downgrade.xlsm'"

$excelVersion = '16.0'
$secKey = "HKCU:\Software\Microsoft\Office\$excelVersion\Excel\Security"
$oldVbom = $null
if (Test-Path $secKey) { $oldVbom = (Get-ItemProperty $secKey -Name AccessVBOM -ErrorAction SilentlyContinue).AccessVBOM }
$changedVbom = $false
if ($oldVbom -ne 1) {
    if (-not $EnableVbaAccess) {
        throw "Excel does not allow access to the VBA project object model. Enable 'Trust access to the VBA project object model' in Excel's Trust Center, or run with -EnableVbaAccess."
    }
    if (-not (Test-Path $secKey)) { New-Item -Path $secKey | Out-Null }
    Set-ItemProperty -Path $secKey -Name AccessVBOM -Value 1 -Type DWord
    $changedVbom = $true
}

$tmp = Join-Path ([IO.Path]::GetTempPath()) ('xlsx-downgrade-build-' + [guid]::NewGuid())
New-Item -ItemType Directory -Path $tmp | Out-Null
$failed = $false
$xl = $null
$xlProcess = $null
$excelsBefore = @(Get-Process EXCEL -ErrorAction SilentlyContinue | ForEach-Object Id)
try {
    $xl = New-Object -ComObject Excel.Application
    $xlProcess = Get-Process EXCEL -ErrorAction SilentlyContinue |
        Where-Object { $excelsBefore -notcontains $_.Id } | Select-Object -First 1
    $xl.Visible = $false
    $xl.DisplayAlerts = $false

    # --- build -------------------------------------------------------------
    $wb = $xl.Workbooks.Add()
    foreach ($f in Get-ChildItem $srcDir -Filter *.bas | Sort-Object Name) {
        $text = [IO.File]::ReadAllText($f.FullName)
        if ($text -match '[^\x00-\x7F]') { throw "$($f.Name) contains non-ASCII characters (VBA import would garble them)" }
        $text = $text -replace "`r?`n", "`r`n"          # VBA import needs CRLF
        $tmpFile = Join-Path $tmp $f.Name
        [IO.File]::WriteAllText($tmpFile, $text, [Text.Encoding]::ASCII)
        [void]$wb.VBProject.VBComponents.Import($tmpFile)
        Write-Host "  imported $($f.Name)"
    }
    New-Item -ItemType Directory -Force -Path $distDir | Out-Null
    if (Test-Path $outFile) { Remove-Item $outFile }
    $wb.SaveAs($outFile, 52)   # 52 = xlOpenXMLWorkbookMacroEnabled
    Write-Host "Built $outFile"

    if ($Test) {
        # --- unit tests ----------------------------------------------------
        $result = $xl.Run("$macroWb!RunAllTests")
        Write-Host "Unit tests: $result"
        if ($result -notmatch '^\d+ passed, 0 failed') { $failed = $true }

        # --- end-to-end: make a workbook the way Excel 365 stores it -------
        $sample = Join-Path $tmp 'sample.xlsx'
        $s = $xl.Workbooks.Add()
        $data = $s.Worksheets.Item(1)
        $data.Name = 'My, sheet'
        # (Formula instead of Value2: PowerShell's COM binder fails on string Value2)
        $values = [ordered]@{ A1 = '5'; B1 = 'a'; A2 = '2'; B2 = 'b'; A3 = '0'; B3 = 'c' }
        foreach ($k in $values.Keys) { $data.Range($k).Formula = $values[$k] }
        $main = $s.Worksheets.Add()
        $main.Name = 'Main'
        $cases = @(
            # cell, formula, expected text after conversion, array formula?
            @('A1', "=_xlfn.IFS('My, sheet'!A1>3,`"big`",'My, sheet'!A1>1,`"mid`",TRUE,`"small`")", 'big',   $false),
            @('A2', "=_xlfn.IFS('My, sheet'!A2>3,`"big`",'My, sheet'!A2>1,`"mid`",TRUE,`"small`")", 'mid',   $false),
            @('A3', "=_xlfn.IFS('My, sheet'!A3>3,`"big`",'My, sheet'!A3>1,`"mid`")",                '#N/A',  $false),
            @('A4', "=_xlfn.CONCAT('My, sheet'!A1:B2)",                                              '5a2b',  $false),
            @('A5', "=LEN(_xlfn.CONCAT('My, sheet'!B1:B3,_xlfn.IFS('My, sheet'!A1>0,`"p`",TRUE,`"n`")))", '4', $false),
            # Excel 2016 refuses _xlfn.IFS in FormulaArray: REPLACE( is a stand-in, patched in the file below
            # From PowerShell, FormulaArray wants the *local* list separator ({0}); VBA always uses ","
            @('A6', ("=SUM(REPLACE('My, sheet'!A1:A3>1{0}1{0}TRUE{0}0))" -f $xl.International(5)), '2', $true),
            @('A7', "=_xlfn.CONCAT('My, sheet'!A:A)",                                                '#NAME?', $false),
            @('A8', "=_xlfn.XLOOKUP(2,'My, sheet'!A1:A3,'My, sheet'!B1:B3)",                         '#NAME?', $false)
        )
        foreach ($c in $cases) {
            if ($c[3]) { $main.Range($c[0]).FormulaArray = $c[1] } else { $main.Range($c[0]).Formula = $c[1] }
        }
        $s.SaveAs($sample, 51)   # 51 = xlOpenXMLWorkbook (.xlsx)
        $s.Close($false)
        Set-FormulaTextInPackage -Path $sample -Find 'REPLACE(' -Replace '_xlfn.IFS('

        $summary = $xl.Run("$macroWb!DowngradeFile", $sample, $false)
        Write-Host "End-to-end: $($summary -replace "`r?`n", ' | ')"

        $copy = Join-Path $tmp 'sample (Excel 2016).xlsx'
        $cw = $xl.Workbooks.Open($copy)
        $xl.CalculateFull()
        $m = $cw.Worksheets.Item('Main')
        foreach ($c in $cases) {
            $cell = $m.Range($c[0])
            $ok = ($cell.Text -eq $c[2])
            if (-not $ok) { $failed = $true }
            Write-Host ("  {0} {1}: {2,-8} {3}" -f ($(if ($ok) { 'ok  ' } else { 'FAIL' })), $c[0], $cell.Text, $cell.Formula)
        }
        $report = $cw.Worksheets.Item('Downgrade report')
        Write-Host ("  report sheet: converted={0}, not converted={1}" -f $report.Range('B6').Text, $report.Range('B7').Text)
        $cw.Close($false)
    }
    $wb.Close($false)
}
finally {
    if ($xl) {
        try { foreach ($w in @($xl.Workbooks)) { $w.Close($false) } } catch { }
        try { $xl.Quit() } catch { Write-Warning "Could not quit Excel: $_" }
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
        $xl = $null
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    }
    # Excel writes its security settings when it exits, so wait for our
    # instance (never the user's own Excel windows) to end before restoring.
    if ($xlProcess) {
        try { $xlProcess | Wait-Process -Timeout 30 -ErrorAction Stop }
        catch { $xlProcess | Stop-Process -Force -ErrorAction SilentlyContinue; Start-Sleep -Seconds 1 }
    }
    if ($changedVbom) {
        if ($null -eq $oldVbom) { Remove-ItemProperty -Path $secKey -Name AccessVBOM -ErrorAction SilentlyContinue }
        else { Set-ItemProperty -Path $secKey -Name AccessVBOM -Value $oldVbom -Type DWord }
        $now = (Get-ItemProperty $secKey -Name AccessVBOM -ErrorAction SilentlyContinue).AccessVBOM
        if ($now -ne $oldVbom) { Write-Warning "Could not restore AccessVBOM (now '$now', was '$oldVbom')" }
        else { Write-Host 'Restored the VBA project access setting.' }
    }
    Remove-Item -Recurse -Force $tmp -ErrorAction SilentlyContinue
}

if ($failed) { Write-Host 'TESTS FAILED' -ForegroundColor Red; exit 1 }
if ($Test) { Write-Host 'All tests passed' -ForegroundColor Green }
