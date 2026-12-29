<#
.SYNOPSIS
    Generates UnicodeScripts.g.cs, the Unicode script data behind \p{Greek} and its kin (#1583).

.DESCRIPTION
    Reads Scripts.txt, ScriptExtensions.txt and PropertyValueAliases.txt of the Unicode Character
    Database and writes one row per script: its names as PCRE2 compares them (lower case, without
    spaces, - or _), the ranges of its Script property, and the ranges whose Script_Extensions list
    names it. Unknown is every code point that Scripts.txt does not list.

    A script of PropertyValueAliases.txt that neither file gives a code point, such as
    Katakana_Or_Hiragana, gets no row, as PCRE2 has no such script.

    The same input gives a byte-identical file.

.PARAMETER UnicodeVersion
    The version of the Unicode Character Database. The default is the one PCRE2 10.46 uses.

.PARAMETER DataPath
    A folder that already holds the three files. Without it they are downloaded from unicode.org.

.EXAMPLE
    ./New-ScriptTable.ps1
#>
#Requires -Version 7
[CmdletBinding()]
param(
    [string] $UnicodeVersion = '16.0.0',
    [string] $DataPath
)

$ErrorActionPreference = 'Stop'
$repo = Resolve-Path (Join-Path $PSScriptRoot '..\..')
$outFile = Join-Path $repo 'src\XLibur\Excel\CalcEngine\Functions\UnicodeScripts.g.cs'
$source = "https://www.unicode.org/Public/$UnicodeVersion/ucd/"
$names = 'Scripts.txt', 'ScriptExtensions.txt', 'PropertyValueAliases.txt'

if (-not $DataPath) {
    $DataPath = Join-Path ([System.IO.Path]::GetTempPath()) "ucd-$UnicodeVersion"
    $null = New-Item -ItemType Directory -Force $DataPath
    foreach ($name in $names) {
        Invoke-WebRequest "$source$name" -OutFile (Join-Path $DataPath $name)
    }
}

# The lines of a data file without comments, each split into its trimmed fields.
function Read-Records([string] $name) {
    $lines = [System.IO.File]::ReadAllLines((Join-Path (Resolve-Path $DataPath) $name))
    $expected = "# $($name.Replace('.txt', "-$UnicodeVersion.txt"))"
    if ($lines[0] -ne $expected) { throw "$name starts with '$($lines[0])', not '$expected'." }
    foreach ($line in $lines) {
        $data = $line.Split('#')[0].Trim()
        if ($data) { , @($data.Split(';').ForEach({ $_.Trim() })) }
    }
}

# A record's "XXXX" or "XXXX..YYYY" field as a first and last code point.
function Read-Range([string] $text) {
    $ends = $text -split '\.\.'
    , @([Convert]::ToInt32($ends[0], 16), [Convert]::ToInt32($ends[-1], 16))
}

# Sorts ranges and joins those that touch or overlap.
function Merge-Ranges($ranges) {
    $merged = [System.Collections.Generic.List[int[]]]::new()
    # @() keeps a single range from being unrolled into its two ends.
    foreach ($range in @($ranges | Sort-Object { $_[0] })) {
        if ($merged.Count -gt 0 -and $range[0] -le $merged[$merged.Count - 1][1] + 1) {
            $merged[$merged.Count - 1][1] = [Math]::Max($merged[$merged.Count - 1][1], $range[1])
        }
        else {
            $merged.Add([int[]]@($range[0], $range[1]))
        }
    }

    , $merged
}

# Ranges as hex text such as "370-373 375-377 37F", wrapped into concatenated C# string literals.
function Format-Ranges($ranges) {
    $lines = [System.Collections.Generic.List[string]]::new()
    $line = ''
    foreach ($range in $ranges) {
        $text = '{0:X}' -f $range[0]
        if ($range[1] -gt $range[0]) { $text += '-{0:X}' -f $range[1] }
        if ($line.Length + $text.Length -gt 96) {
            $lines.Add($line)
            $line = ''
        }

        $line += "$text "
    }

    $lines.Add($line.TrimEnd())
    ($lines | ForEach-Object { "`"$_`"" }) -join " +`r`n                "
}

# Every name of each script, keyed by its four-letter code.
$aliases = [ordered]@{}
foreach ($record in Read-Records 'PropertyValueAliases.txt') {
    if ($record[0] -ne 'sc') { continue }
    $loose = $record[1..($record.Count - 1)].ForEach({ ($_ -replace '[-_ ]').ToLowerInvariant() })
    $aliases[$record[1]] = @{ Long = $record[2]; Names = @($loose | Select-Object -Unique) }
}

$codeOfLong = @{}
foreach ($code in $aliases.Keys) { $codeOfLong[$aliases[$code].Long] = $code }

$scripts = @{}
$extensions = @{}
foreach ($code in $aliases.Keys) {
    $scripts[$code] = [System.Collections.Generic.List[object]]::new()
    $extensions[$code] = [System.Collections.Generic.List[object]]::new()
}

$listed = [System.Collections.Generic.List[object]]::new()
foreach ($record in Read-Records 'Scripts.txt') {
    $code = $codeOfLong[$record[1]]
    if (-not $code) { throw "Scripts.txt names the unknown script $($record[1])." }
    $range = Read-Range $record[0]
    $scripts[$code].Add($range)
    $listed.Add($range)
}

foreach ($record in Read-Records 'ScriptExtensions.txt') {
    $range = Read-Range $record[0]
    foreach ($code in ($record[1] -split '\s+')) {
        if (-not $extensions.ContainsKey($code)) { throw "ScriptExtensions.txt names the unknown script $code." }
        $extensions[$code].Add($range)
    }
}

# Unknown: the gaps between the listed code points, surrogates included.
$next = 0
foreach ($range in (Merge-Ranges $listed)) {
    if ($range[0] -gt $next) { $scripts['Zzzz'].Add(@($next, ($range[0] - 1))) }
    $next = $range[1] + 1
}

if ($next -le 0x10FFFF) { $scripts['Zzzz'].Add(@($next, 0x10FFFF)) }

$codes = [string[]]@($aliases.Keys)
[Array]::Sort($codes, [StringComparer]::Ordinal)

$out = [System.Collections.Generic.List[string]]::new()
$out.Add('// <auto-generated/>')
$out.Add("// Generated by tools/unicode-scripts/New-ScriptTable.ps1 from Unicode $UnicodeVersion")
$out.Add("// $source")
$out.Add("// $($names -join ', '). Do not edit; run the generator again.")
$out.Add('// The data is under the Unicode License v3; see THIRD-PARTY-NOTICES.md.')
$out.Add('#nullable enable')
$out.Add('')
$out.Add('namespace XLibur.Excel.CalcEngine.Functions;')
$out.Add('')
$out.Add('internal static partial class UnicodeScripts')
$out.Add('{')
$out.Add('    private static Script[] CreateTable() =>')
$out.Add('    [')
foreach ($code in $codes) {
    if ($scripts[$code].Count -eq 0 -and $extensions[$code].Count -eq 0) { continue }
    $quoted = $aliases[$code].Names.ForEach({ "`"$_`"" }) -join ', '
    $out.Add('        new(')
    $out.Add("            [$quoted],")
    $out.Add("            $(Format-Ranges (Merge-Ranges $scripts[$code])),")
    $out.Add("            $(Format-Ranges (Merge-Ranges $extensions[$code]))),")
}

$out.Add('    ];')
$out.Add('}')

[System.IO.File]::WriteAllText($outFile, (($out -join "`r`n") + "`r`n"), [System.Text.UTF8Encoding]::new($false))
Write-Host "Wrote $outFile"
