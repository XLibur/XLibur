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

    argument-contexts.tsv holds a row a function: function, min and max argument counts, then the
    recorded patterns. Each but the tenth has a character an argument, for one kind of argument and
    one place the function is called: '@' is an argument Excel writes an @ before, '-' one it keeps
    as an array, 'R' one Excel refuses (an operator where it needs a reference), '?' one Excel
    dropped. The kinds are a range under an operator, an array constant, a call that returns an
    array, and a range. The places are the top of the formula and inside SUMPRODUCT, and for a
    constant also inside SUM. The tenth pattern is for a call of the function itself, see
    Get-CallPattern. The last three are for the array constant of an INDIRECT given as the
    argument, at the top, inside SUM and inside SUMPRODUCT, with 'C' where Excel writes the @
    before the INDIRECT instead. To add a function, add a row with its name and argument counts.

    -GridOnly records grid.tsv alone, which takes seconds where argument-contexts.tsv takes minutes.

    It starts its own Excel instance, closes only the workbook it created and quits only that
    instance. Existing Excel windows are never touched.
#>
[CmdletBinding()]
param([switch] $GridOnly)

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

# The kinds of argument recorded. Each writes argument $n so that it can be told from the others
# in the formula Excel stores.
$operator = { param($n) "A1:A3+$n" }
$constant = { param($n) "{$n,91}" }
$call = { param($n) "ROW(A$($n):A9$n)" }
$reference = { param($n) "A$($n):A9$n" }

# An array constant given to INDIRECT, whose result is an array of references. The @ is looked for
# before the constant, which is where Excel writes it.
$indirectConstant = { param($n) "{""A$n"";""B$n""}" }
$indirect = { param($n) "INDIRECT($(& $indirectConstant $n))" }

# The recorded columns, in order: a kind of argument, and what the function is called inside.
$columns = @(
    @($operator, ''), @($operator, 'SUMPRODUCT'),
    @($constant, ''), @($constant, 'SUM'), @($constant, 'SUMPRODUCT'),
    @($call, ''), @($call, 'SUMPRODUCT'),
    @($reference, ''), @($reference, 'SUMPRODUCT'))

# Recorded after the column for a call of the function itself.
$indirectColumns = @(@($indirect, ''), @($indirect, 'SUM'), @($indirect, 'SUMPRODUCT'))

# The pattern of a formula with $count arguments of one kind, or 'R' when Excel refuses it.
function Read-Pattern($range, [string] $formula, [int] $count, [scriptblock] $operand) {
    try {
        $range.Formula = $formula
        $stored = [string]$range.Formula2
    }
    catch { return 'R' }
    finally { $range.ClearContents() | Out-Null }

    $marker = if ($operand -eq $indirect) { $indirectConstant } else { $operand }
    $chars = foreach ($i in 1..$count) {
        $written = [regex]::Escape((& $marker $i))
        $call = [regex]::Escape((& $operand $i))
        if ($stored -match "@$written(?!\d)") { '@' }
        elseif ($marker -ne $operand -and $stored -match "@$call") { 'C' }
        elseif ($stored -match "$written(?!\d)") { '-' }
        else { '?' }
    }
    return -join $chars
}

function Get-Pattern($range, [string] $call, [int] $count, [string] $open, [string] $close, [scriptblock] $operand) {
    $operands = 1..$count | ForEach-Object { & $operand $_ }
    $pattern = Read-Pattern $range "=$open$call($($operands -join ','))$close" $count $operand
    if ($pattern -ne 'R') { return $pattern }

    # Some parameter needs a reference. Try one argument at a time, the other arguments bare ranges.
    $chars = foreach ($i in 1..$count) {
        $arguments = 1..$count | ForEach-Object { if ($_ -eq $i) { & $operand $_ } else { 'A1:A3' } }
        $one = Read-Pattern $range "=$open$call($($arguments -join ','))$close" $count $operand
        if ($one -eq 'R') { 'R' } else { $one[$i - 1] }
    }
    return -join $chars
}

# The pattern for the most arguments Excel accepts, of the counts tried.
function Get-WidestPattern($range, [string] $call, [int[]] $counts, [string] $open, [string] $close, [scriptblock] $operand) {
    foreach ($count in $counts) {
        $pattern = Get-Pattern $range $call $count $open $close $operand
        if ($pattern -notmatch '^R+$') { return $pattern }
    }
    return 'R'
}

# Where Excel writes an @ before a call of the function, its arguments bare ranges: as an argument
# of SUM, as the index of CHOOSE inside SUMPRODUCT, and as the row of INDEX inside SUMPRODUCT. A
# character each, or 'R' when Excel refuses every count of arguments.
function Get-CallPattern($range, [string] $call, [int[]] $counts) {
    $marked = "@$([regex]::Escape($call))\("
    foreach ($count in $counts) {
        $written = "$call($((@('A1:A3') * $count) -join ','))"
        $chars = foreach ($formula in "=SUM($written)", "=SUMPRODUCT(CHOOSE($written,5,7))", "=SUMPRODUCT(INDEX(A1:B3,$written,1))") {
            try {
                $range.Formula = $formula
                if ([string]$range.Formula2 -match $marked) { '@' } else { '-' }
            }
            catch { 'R' }
            finally { $range.ClearContents() | Out-Null }
        }
        $pattern = -join $chars
        if ($pattern -notmatch 'R') { return $pattern }
    }
    return 'R'
}

function Get-ColumnPattern($range, [string] $function, [int[]] $counts, $column) {
    $operand, $outer = $column
    if ($outer) { return Get-WidestPattern $range $function $counts "$outer(" ')' $operand }
    return Get-WidestPattern $range $function $counts '' '' $operand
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
        $patterns = foreach ($column in $columns) { Get-ColumnPattern $range $function $counts $column }
        $asArgument = Get-CallPattern $range $function $counts
        $indirectPatterns = foreach ($column in $indirectColumns) { Get-ColumnPattern $range $function $counts $column }
        $out.Add((@($function, $min, $max) + $patterns + $asArgument + $indirectPatterns) -join "`t")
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
    if (-not $GridOnly) { Write-ArgumentContexts $ws (Join-Path $dir 'argument-contexts.tsv') $stamp }
}
finally {
    if ($wb) { $wb.Close($false) | Out-Null }
    if ($xl) { $xl.Quit() }
    foreach ($o in @($ws, $wb, $xl)) { if ($o) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($o) } }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
