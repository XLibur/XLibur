<#
.SYNOPSIS
    Records where Excel implicitly intersects a range inside a normal formula.

.DESCRIPTION
    Windows only, needs desktop Excel. A formula entered with Range.Formula has the semantics of
    Excel 2016, and Range.Formula2 then shows an @ at each place Excel intersects. The script
    records two files beside the test resources, in place:

    grid.tsv holds formulas, each in a cell: cell, formula, then the recorded excel_formula (with
    the @ Excel added), excel_value and excel_type. The line '# setup:' lists the cells every
    formula reads, as ref=formula pairs separated by ';'.

    argument-contexts.tsv holds a row a function: function, min and max argument counts, then two
    recorded patterns with a character an argument, for the function at the top of the formula and
    inside SUMPRODUCT. '@' is an argument Excel intersects, '-' one it keeps as an array, 'R' one
    for which Excel refuses an operator (it needs a reference), '?' one Excel dropped. To add a
    function, add a row with its name and argument counts.

    It starts its own Excel instance, closes only the workbook it created and quits only that
    instance. Existing Excel windows are never touched.
#>
[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
$inv = [System.Globalization.CultureInfo]::InvariantCulture
$repo = Resolve-Path (Join-Path $PSScriptRoot '..\..')
$dir = Join-Path $repo 'src\XLibur.Tests\Resource\Other\ImplicitIntersection'
$utf8 = New-Object System.Text.UTF8Encoding($false)

function ConvertTo-Cell($range) {
    $value = $range.Value2
    if ($null -eq $value) { return @('', 'empty') }
    if ($value -is [double]) { return @($value.ToString('R', $inv), 'number') }
    if ($value -is [bool]) { return @($(if ($value) { 'TRUE' } else { 'FALSE' }), 'bool') }
    if ($value -is [int]) { return @([string]$range.Text, 'error') }
    return @([string]$value, 'text')
}

function Write-Grid($ws, [string] $file, [string] $stamp) {
    $lines = [System.IO.File]::ReadAllLines($file)
    $setup = @($lines | Where-Object { $_.StartsWith('# setup: ') })[0].Substring(9)
    foreach ($pair in $setup.Split(';')) {
        $ref, $formula = $pair.Split('=', 2)
        $ws.Range($ref).Formula = "=$formula"
    }

    $out = New-Object System.Collections.Generic.List[string]
    $out.Add("# excel_build: $stamp")
    foreach ($line in $lines) {
        if ($line.StartsWith('# excel_build:')) { continue }
        if ($line.StartsWith('#')) { $out.Add($line); continue }
        $cell, $formula = $line.Split("`t")[0..1]
        $range = $ws.Range($cell)
        $range.Formula = $formula
        $value, $type = ConvertTo-Cell $range
        $out.Add(($cell, $formula, [string]$range.Formula2, $value, $type) -join "`t")
        $range.ClearContents() | Out-Null
    }
    [System.IO.File]::WriteAllLines($file, $out, $utf8)
    $ws.Cells.Clear() | Out-Null
}

# The pattern of a formula with $count arguments, each A1:A3+n, or 'R' when Excel refuses it.
function Read-Pattern($range, [string] $formula, [int] $count) {
    try {
        $range.Formula = $formula
        $stored = [string]$range.Formula2
    }
    catch { return 'R' }
    finally { $range.ClearContents() | Out-Null }

    $chars = foreach ($i in 1..$count) {
        if ($stored -match "@A1:A3\+$i(?!\d)") { '@' } elseif ($stored -match "A1:A3\+$i(?!\d)") { '-' } else { '?' }
    }
    return -join $chars
}

function Get-Pattern($range, [string] $call, [int] $count, [string] $open, [string] $close) {
    $operands = 1..$count | ForEach-Object { "A1:A3+$_" }
    $pattern = Read-Pattern $range "=$open$call($($operands -join ','))$close" $count
    if ($pattern -ne 'R') { return $pattern }

    # Some parameter needs a reference. Try one operator at a time, the other arguments bare ranges.
    $chars = foreach ($i in 1..$count) {
        $arguments = 1..$count | ForEach-Object { if ($_ -eq $i) { "A1:A3+$_" } else { 'A1:A3' } }
        $one = Read-Pattern $range "=$open$call($($arguments -join ','))$close" $count
        if ($one -eq 'R') { 'R' } else { $one[$i - 1] }
    }
    return -join $chars
}

# The pattern for the most arguments Excel accepts, of the counts tried.
function Get-WidestPattern($range, [string] $call, [int[]] $counts, [string] $open, [string] $close) {
    foreach ($count in $counts) {
        $pattern = Get-Pattern $range $call $count $open $close
        if ($pattern -notmatch '^R+$') { return $pattern }
    }
    return 'R'
}

function Write-ArgumentContexts($ws, [string] $file, [string] $stamp) {
    $range = $ws.Range('E2')
    $out = New-Object System.Collections.Generic.List[string]
    $out.Add("# excel_build: $stamp")
    foreach ($line in [System.IO.File]::ReadAllLines($file)) {
        if ($line.StartsWith('# excel_build:')) { continue }
        if ($line.StartsWith('#')) { $out.Add($line); continue }
        $function, $min, $max = $line.Split("`t")[0..2]
        $least = [Math]::Max([int]$min, 1)
        $counts = if ([int]$max -le 9) { [int]$max..$least } else { ($least + 4)..$least }
        $top = Get-WidestPattern $range $function $counts '' ''
        $nested = Get-WidestPattern $range $function $counts 'SUMPRODUCT(' ')'
        $out.Add(($function, $min, $max, $top, $nested) -join "`t")
    }
    [System.IO.File]::WriteAllLines($file, $out, $utf8)
}

$xl = $null; $wb = $null; $ws = $null
try {
    $xl = New-Object -ComObject Excel.Application
    $xl.Visible = $false
    $xl.DisplayAlerts = $false
    $wb = $xl.Workbooks.Add()
    $ws = $wb.Worksheets.Item(1)
    $stamp = "$($xl.Version).$($xl.Build)"

    Write-Grid $ws (Join-Path $dir 'grid.tsv') $stamp
    Write-ArgumentContexts $ws (Join-Path $dir 'argument-contexts.tsv') $stamp
}
finally {
    if ($wb) { $wb.Close($false) | Out-Null }
    if ($xl) { $xl.Quit() }
    foreach ($o in @($ws, $wb, $xl)) { if ($o) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($o) } }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
