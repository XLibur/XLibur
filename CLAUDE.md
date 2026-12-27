# CLAUDE.md

## Project Overview

XLibur is a .NET library for reading, manipulating, and writing Excel 2007+ (.xlsx, .xlsm) files. It also reads .xlsb files, by converting them to .xlsx in memory (`Excel/IO/Binary`), and never writes them. It provides an intuitive interface over the OpenXML API, enabling Excel file creation without the Excel application. Licensed under MIT.

- **Repository:** https://github.com/XLibur/XLibur

## Project Structure

All projects live under `src/`. The solutions, `Directory.Build.*`, `XLibur.Report.props` and
`global.json` stay at the repository root.

- **XLibur** - Core library
- **XLibur.Tests** - NUnit test suite
- **XLibur.Examples** - Example applications
- **XLibur.Benchmarks** - BenchmarkDotNet performance benchmarks
- **XLibur.PerfReport** (+ `.Tests`) - release benchmark history tool (spec 57); see `performance.yml` below

Solution uses `.slnx` format (modern MSBuild Solution Extension).

## Build

- **Target Frameworks:** net8.0, net9.0, net10.0, net11.0 (libraries); tests run on net8.0 and net10.0
- **SDK:** .NET 11 (`11.0.100`), pinned in `global.json`
- **Nullable Reference Types:** Enabled
- **Warnings as Errors:** Enabled (TreatWarningsAsErrors=true)
- **CI:** GitHub Actions with .NET 8.0.x and 10.0.x, plus the .NET 11 SDK (`11.0.100`)

## Versioning

- **MinVer** derives version from git tags (e.g. `v0.105.0`)
- Tag prefix: `v`
- No hardcoded `<Version>` in project files

## CI/CD

- **build-and-test.yml** - Builds, tests, and runs SonarCloud analysis on push to main and PRs
- **release.yml** - Triggered by `v*` tags; publishes NuGet package and creates GitHub Release
- **performance.yml** - Separate from `release.yml`, never called by it. `release-publish.yml` starts it by
  `workflow_dispatch` (input `tag`) in a non-blocking job after the release, because a release published with
  `GITHUB_TOKEN` does not fire `release: published`; a dispatch without a tag is a manual run. Runs the `[BenchmarkCategory("CI")]` benchmarks, records them on the orphan `perf-history` branch
  via `src/XLibur.PerfReport` (writes `docs/performance.md` there), and opens/updates one `performance` issue on an
  allocation rise over 5%. A PR touching `src/XLibur.Benchmarks/**` runs a dry smoke job. Spec 57.
- **release-drafter.yml** - Maintains draft release notes from merged PRs (label-based categorization)
- **CodeRabbit** - AI code review on PRs (configured via `.coderabbit.yaml`)
- **Secrets required:** `SONAR_TOKEN`, `NUGET_API_KEY`

## Testing

- **Framework:** TUnit 1.x, running on Microsoft.Testing.Platform (not VSTest).
  `global.json` opts `dotnet test` into the MTP runner, so runner options are passed
  directly (`--coverage`, `--report-trx`) rather than via VSTest data collectors.
- **Assertions are awaitable** — `await Assert.That(actual).IsEqualTo(expected)`. A missing
  `await` means the assertion never runs and the test passes regardless, so CS4014 should be
  treated as an error, not a warning.
- **Execution:** serial. `[assembly: NotInParallel]` in `TestInfrastructure.cs` preserves the
  NUnit behaviour; the suite shares temp files, the calc engine, the font engine and culture.
- **Culture:** en-US by default, applied per test by `TestDefaults.ApplyCulture`. Override a
  single test or class with `[SetCulture("cs-CZ")]` (a local shim, not a TUnit attribute).
- **Coverage:** Coverlet is incompatible with MTP. Use
  `Microsoft.Testing.Extensions.CodeCoverage` (`--coverage --coverage-output-format xml`),
  which SonarCloud reads via `sonar.cs.vscoveragexml.reportsPaths`.
- **Allocation tests count the test's own thread:** `GC.GetAllocatedBytesForCurrentThread()`,
  never `GC.GetTotalAllocatedBytes`. The total counts every thread in the process, and under
  CI's `--coverage` other threads allocate during a measured loop: `1+2` measured 125 bytes
  a call instead of 105, and tests failed by a few bytes, depending on timing. A local run
  without `--coverage` does not show it. To check a ceiling as CI does, run the whole suite
  with `--coverage`.
- **Mutation testing is currently blocked.** Stryker.NET drives tests through VsTest and
  does not support Microsoft.Testing.Platform, so `dotnet stryker` aborts test discovery and
  finds 0 tests. Tracked upstream at stryker-mutator/stryker-net#3094. `stryker-config.json`
  and the tool manifest are left in place for when support lands.

### "Zero tests ran" / exit code 5 — filter syntax, not a broken suite

`dotnet test` reports an unknown runner option as `Zero tests ran` + `Exit code: 5` and
swallows the real message. Nothing is wrong with discovery; the argument was rejected before
any test ran. Run the built test executable directly to see the truth:

```
src/XLibur.Tests/bin/Debug/net10.0/XLibur.Tests.exe --filter Foo
  -> Unknown option '--filter'
```

Distinguish the two exit codes:

- **Exit 5 = invalid command line.** A VSTest-era option was passed. `--filter`,
  `--logger`, `--collect` and `--blame` do **not** exist on this runner.
- **Exit 8 = zero tests genuinely matched.** The filter is valid but selected nothing.

**Filtering uses `--treenode-filter`, not `--filter`:**

```
dotnet test src/XLibur.Tests/XLibur.Tests.csproj -f net10.0 --treenode-filter "/*/*/PivotFilterCriteriaTests/*"
```

The path is `/Assembly/Namespace/Class/Test`; `*` wildcards each segment.

Other notes:

- Pass `-f net10.0`. The test projects multi-target `net8.0;net10.0`, so an unfiltered run
  executes the whole suite twice.
- MSBuild options still work — `-v n`, `--no-build`, `-c Release` are handled by the
  `dotnet test` wrapper and never reach the runner.
- **Do not filter at solution level.** `dotnet test XLibur.slnx --treenode-filter ...` exits 8
  even when every selected test passes, because the other six test projects each match zero
  tests. Neither `--minimum-expected-tests 0` nor `--zero-tests-policy` suppresses it (valid
  values are `allow-skipped` and `strict` — there is no `ignore`). Name the specific
  `.csproj` instead.
- `--diagnostic` writes a `log_*.diag` file when the cause is still unclear.
- See also https://tunit.dev/docs/troubleshooting/

## Key Dependencies

- **XLibur.DocumentFormat.OpenXml** 3.5.102 - Core OpenXML implementation; our fork of the Open XML SDK
  3.5.1 with allocation and read-path improvements ([source](https://github.com/XLibur/Open-XML-SDK),
  [upstream](https://github.com/dotnet/Open-XML-SDK)). Namespaces are unchanged (`DocumentFormat.OpenXml.*`),
  but the assemblies are renamed `XLibur.DocumentFormat.OpenXml*.dll` and replace both
  `DocumentFormat.OpenXml` and `DocumentFormat.OpenXml.Framework`. The version lives in
  `XLiburOpenXmlVersion` in `Directory.Build.props`.
  - **The XLibur package hides the fork from consumers' compilers** (`PrivateAssets="compile;..."` on the
    reference, so the nuspec says `exclude="Compile,..."`). A consumer can then reference Microsoft's
    `DocumentFormat.OpenXml` too without CS0433, and both load side by side. This holds only while the public
    API exposes no OpenXml type: never add one to a public signature, or the type is unusable to consumers.
  - Because of that, a project in this repo that names an OpenXml type (`XLibur.Tests`, `XLibur.Benchmarks`,
    `XLibur.Fuzz`, `XLibur.Operations`) needs its own `<PackageReference Include="XLibur.DocumentFormat.OpenXml"
    Version="$(XLiburOpenXmlVersion)" />`. A `ProjectReference` to XLibur does not carry it, and the build
    fails with CS0246 on `DocumentFormat`.
- **XLibur.ExcelNumberFormat** 1.3.0 - Excel number formatting; our fork of ExcelNumberFormat, same
  `ExcelNumberFormat` namespace ([source](https://github.com/XLibur/ExcelNumberFormat),
  [upstream](https://github.com/andersnm/ExcelNumberFormat))
- **PinataLabs.Typography** 1.1.1 - Font handling in `XLibur.Fonts.PinataLabs`, the engine
  `XLibur.Tests`, the benchmarks and the fuzzer register; an Apache 2.0 fork of SixLabors.Fonts
  1.x with the namespace renamed to `PinataLabs.Typography` ([source](https://github.com/PinataLabs/Typography)).
  It replaced `XLibur.Fonts.SixLabors.V1` (SixLabors.Fonts 1.0.1). Keep it on a stable version:
  a prerelease dependency fails the pack with NU5104 under warnings-as-errors
- **SixLabors.Fonts** 2.1.3 - Font handling in `XLibur.Fonts.SixLabors` only
- **XLibur.ClosedXML.Parser** 5.4.0 - Parser utilities; our fork of ClosedXML.Parser.
  Since 5.0.0 the assembly is `XLibur.ClosedXML.Parser` and the namespace is `XLibur.Parser`
  (`using XLibur.Parser;`), so it loads side by side with upstream ClosedXML ([source](https://github.com/XLibur/ClosedXML.Parser),
  [upstream](https://github.com/ClosedXML/ClosedXML.Parser))
- **XLibur.RBush** 6.0.0 - Spatial indexing; our fork of RBush (namespace is still `RBush`)
- **System.IO.Hashing** 10.0.16 - Vectorised CRC-32 for the zip entries a save writes. Do not move it to
  11.0.x while XLibur targets net8.0: that version warns every net8.0 consumer at build

## Shell Commands

- Do not use compound commands (e.g., `&&`, `||`, `;`) in Bash tool calls. Run each command as a separate Bash tool invocation.
- Never use compound commands with bash or git. Each command must be its own separate Bash tool call.
- Never use `cd <folder> && git <params>` style commands. Use absolute paths or set the working directory separately.
- Never pass a multi-line commit message as an inline PowerShell here-string (e.g. ``git commit -m @'...'@``). When used in a Bash-shell, each `@` will be interpreted as part of the commit message. Omit the `@` characters, e.g. ``git commit -m '...'``.

### Do not use `sed -i` to edit tracked files — it strips the CR

`.gitattributes` checks every source file out as CRLF (`* text=auto eol=crlf`), matching
`end_of_line = crlf` in `.editorconfig`. Git Bash's `sed -i` rewrites the file with LF
endings, so a one-line change turns into a whole-file diff:

```
sed -i '/<Nullable>/d' src/XLibur/XLibur.csproj
git diff --stat   ->  src/XLibur/XLibur.csproj | 109 +++++-----   # 55-line file
```

This is the cause of the `.csproj` churn that keeps recurring. Two further traps:

- `git add --renormalize` does **not** fix it. It makes things worse, because it then wants
  to convert files you never touched.
- Only some files show it, so a spot check on one file is not proof the batch was clean.

Use instead, in rough order of preference:

1. The **Edit / Write tools** — they preserve the file's existing endings.
2. A bash line array, which keeps the `\r` as part of each line's content:

   ```bash
   mapfile -t lines < "$f"
   lines[$i]="${lines[$i]/old/new}"      # the trailing \r rides along untouched
   printf '%s\n' "${lines[@]}" > "$f"
   ```

Whichever you use, verify with `git diff --numstat` afterwards: a file whose changed-line
count is near its total line count has been rewritten, not edited.

## Dependencies

- Do NOT upgrade SixLabors.Fonts. Newer versions have a conflicting commercial license.
