<#
.SYNOPSIS
    Records the code CELL("format") gives for each number format in CellFormatCodes.tsv (#1372).

.DESCRIPTION
    Windows only, needs desktop Excel. The file has a row for each number format: format, then the
    recorded stored (the format as Excel stores it after Range.NumberFormat sets it, which is what a
    saved file holds), code (CELL("format")), color (CELL("color")) and parentheses
    (CELL("parentheses")). To add a format, add a row with the format alone, then run the script.

    Excel names the color info type in the language of its user interface: "color" in English
    (United States), "colour" in English (United Kingdom), where "color" is #VALUE!. The script uses
    the name that is not #VALUE!.

    It starts its own Excel instance, closes only the workbook it created and quits only that
    instance. Existing Excel windows are never touched.
#>
[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
$repo = Resolve-Path (Join-Path $PSScriptRoot '..\..')
$file = Join-Path $repo 'src\XLibur.Tests\Resource\Other\CellFormatCodes.tsv'

$xl = $null; $wb = $null; $ws = $null
try {
    $xl = New-Object -ComObject Excel.Application
    $xl.Visible = $false
    $xl.DisplayAlerts = $false
    $wb = $xl.Workbooks.Add()
    $ws = $wb.Worksheets.Item(1)

    $ws.Range('A1').Value2 = -1.5
    $ws.Range('K1').Formula = '=CELL("format",A1)'
    $ws.Range('K2').Formula = '=CELL("color",A1)'
    $xl.Calculate()
    if ($ws.Range('K2').Value2 -is [int]) { $ws.Range('K2').Formula = '=CELL("colour",A1)' }
    $ws.Range('K3').Formula = '=CELL("parentheses",A1)'

    $out = New-Object System.Collections.Generic.List[string]
    $out.Add("# excel_build: $($xl.Version).$($xl.Build), user interface language $($xl.LanguageSettings.LanguageID(2))")
    $out.Add('# format, stored, code, color, parentheses')
    foreach ($line in [System.IO.File]::ReadAllLines($file)) {
        if ($line -match '^# (excel_build:|format,)') { continue }
        $format = $line.Split("`t")[0]
        $ws.Range('A1').NumberFormat = $format
        $xl.Calculate()
        $values = foreach ($ref in 'K1', 'K2', 'K3') { [string]$ws.Range($ref).Value2 }
        $stored = $ws.Range('A1').NumberFormat
        $out.Add((@($format, $stored) + $values) -join "`t")
        # A workbook holds about 250 custom formats, so each is deleted once recorded. A built-in
        # format cannot be deleted.
        $ws.Range('A1').NumberFormat = 'General'
        try { $wb.DeleteNumberFormat($stored) } catch { Write-Verbose "Kept built-in format $stored" }
    }
    [System.IO.File]::WriteAllLines($file, $out, (New-Object System.Text.UTF8Encoding($false)))
    Write-Host "Recorded $($out.Count - 2) formats in $file"
}
finally {
    if ($wb) { $wb.Close($false) | Out-Null }
    if ($xl) { $xl.Quit() }
    foreach ($o in @($ws, $wb, $xl)) { if ($o) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($o) } }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
