<#
.SYNOPSIS
    Records what MOD gives for each row of ModNearSmallestNormal.tsv, to the bit (#1369).

.DESCRIPTION
    Windows only, needs desktop Excel. The corpus compares numbers within a tolerance, and a formula
    cannot hold a number of 17 digits, so these cases have a file of their own. Each row has four
    doubles a, b, c and d as 16 hexadecimal digits, then the recorded result and a note. The number is
    (a-b) and the divisor is (c-d), so that a row can give MOD a subnormal number: b and d are 0
    for a normal one. The script sets the four cells with Range.Value2, which keeps every bit, and
    records the bits of =MOD((A-B),(C-D)), or the error.

    To add a case, add a row with the four doubles and an empty result, then run the script.

    It starts its own Excel instance, closes only the workbook it created and quits only that
    instance. Existing Excel windows are never touched.
#>
[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
$repo = Resolve-Path (Join-Path $PSScriptRoot '..\..')
$file = Join-Path $repo 'src\XLibur.Tests\Resource\Other\ModNearSmallestNormal.tsv'
$errors = @{ -2146826281 = '#DIV/0!'; -2146826252 = '#NUM!'; -2146826273 = '#VALUE!' }

$rows = @([System.IO.File]::ReadAllLines($file) | Where-Object { $_ -notmatch '^# ' } | ForEach-Object { , $_.Split("`t") })
$cells = New-Object 'object[,]' $rows.Count, 4
for ($i = 0; $i -lt $rows.Count; $i++) {
    foreach ($c in 0..3) { $cells[$i, $c] = [BitConverter]::Int64BitsToDouble([Convert]::ToInt64($rows[$i][$c], 16)) }
}

$xl = $null; $wb = $null; $ws = $null
try {
    $xl = New-Object -ComObject Excel.Application
    $xl.Visible = $false
    $xl.DisplayAlerts = $false
    $wb = $xl.Workbooks.Add()
    $ws = $wb.Worksheets.Item(1)
    $last = $rows.Count
    $ws.Range("A1:D$last").Value2 = $cells
    $ws.Range("E1:E$last").Formula = '=MOD((A1-B1),(C1-D1))'
    $xl.Calculate()
    $results = $ws.Range("E1:E$last").Value2

    $out = New-Object System.Collections.Generic.List[string]
    $out.Add("# excel_build: $($xl.Version).$($xl.Build)")
    $out.Add('# a, b, c, d, excel, note: excel is MOD((a-b),(c-d)); each double is its 64 bits in hexadecimal')
    for ($i = 0; $i -lt $rows.Count; $i++) {
        $value = $results[($i + 1), 1]
        $recorded = if ($value -is [double]) { '{0:X16}' -f [BitConverter]::DoubleToInt64Bits($value) } else { $errors[[int]$value] }
        if (-not $recorded) { throw "Row $($i + 1): unexpected result $value" }
        $out.Add((@($rows[$i][0..3]) + $recorded + $rows[$i][5]) -join "`t")
    }
    [System.IO.File]::WriteAllLines($file, $out, (New-Object System.Text.UTF8Encoding($false)))
    Write-Host "Recorded $($rows.Count) cases in $file"
}
finally {
    if ($wb) { $wb.Close($false) | Out-Null }
    if ($xl) { $xl.Quit() }
    foreach ($o in @($ws, $wb, $xl)) { if ($o) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($o) } }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
