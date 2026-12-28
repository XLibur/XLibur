# XLibur

<img src="resources/logo/logo.png" alt="XLibur logo" width="360" />

[![Build and Test](https://github.com/XLibur/XLibur/actions/workflows/build-and-test.yml/badge.svg)](https://github.com/XLibur/XLibur/actions/workflows/build-and-test.yml)
[![NuGet](https://img.shields.io/nuget/v/XLibur.svg)](https://www.nuget.org/packages/XLibur)
[![NuGet Downloads](https://img.shields.io/nuget/dt/XLibur.svg)](https://www.nuget.org/packages/XLibur)
[![SonarCloud Quality Gate](https://sonarcloud.io/api/project_badges/measure?project=XLibur_XLibur&metric=alert_status)](https://sonarcloud.io/dashboard?id=XLibur_XLibur)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)

XLibur is a [high-performance, memory-efficient](https://jafin.github.io/XLBench/charts.html) .NET library for reading, manipulating, and writing Microsoft Excel files (.xlsx, .xlsm). 
It also reads Excel Binary Workbooks (.xlsb), which it saves as .xlsx. 
Designed for speed and reduced memory consumption, it offers significant performance advantages over comparable libraries.

📖 **[Documentation](https://xlibur.github.io/XLibur/)** ·
[Getting Started](https://xlibur.github.io/XLibur/getting-started) ·
[Migration from ClosedXML](#migration-from-closedxml) ·
[Benchmarks](https://jafin.github.io/XLBench/charts.html)

## Install

The recommended package is **`XLibur.Bundle`**, which installs the core library together with the
default font engine and behaves like ClosedXML out of the box:

```sh
dotnet add package XLibur.Bundle
```

Or via the Package Manager console:

```sh
PM> Install-Package XLibur.Bundle
```

## Quick start

XLibur lets you create and manipulate Excel files without Excel installed — a common use case is
generating reports on a web server.

```csharp
using (var workbook = new XLWorkbook())
{
    var worksheet = workbook.Worksheets.Add("Sample Sheet");
    worksheet.Cell("A1").Value = "Hello World!";
    worksheet.Cell("A2").FormulaA1 = "=MID(A1, 7, 5)";
    workbook.SaveAs("HelloWorld.xlsx");
}
```

More in the [Getting Started guide](https://xlibur.github.io/XLibur/getting-started).



## Report templating

`XLibur.Report` generates reports from `.xlsx` templates: author the report in Excel, bind .NET data
to it, and generate the finished workbook. Charts, pivot tables and pictures survive range expansion,
which is the part comparable libraries do not do.

```csharp
using var template = new XLTemplate("SalesReport.xlsx");
template.AddVariable("Company", "Contoso");
template.AddVariable("Sales", sales);
template.Generate();
template.SaveAs("SalesReport-2026.xlsx");
```

See [docs/report-templating.md](docs/report-templating.md) for the template language and tag
reference, and [XLibur.Report.Examples](src/XLibur.Report.Examples/README.md) for ten worked examples.

## Trimming and native AOT

`XLibur` and the three font packages build with the trim and AOT analyzers on (`IsAotCompatible`) and
produce no warnings. A smoke app, [src/XLibur.AotSmoke](src/XLibur.AotSmoke), is published trimmed
(`PublishTrimmed`, `TrimMode=full`) and with `PublishAot`, run, and compared with a JIT run in CI. It
creates a workbook with values, styles, formulas, a table and a chart, saves it, reloads it and checks
the result.

| Package | Trimmed | Native AOT | Notes |
|---|---|---|---|
| `XLibur` | supported | supported | `InsertData`, `InsertTable`, `AppendData` and `ReplaceData` over your own types warn: see below. |
| `XLibur.Fonts.SkiaSharp` | supported | supported | The default engine. Referencing the package is enough; no registration call. |
| `XLibur.Fonts.PinataLabs` | supported | supported | Call `PinataLabsFontBootstrap.Register()` at start-up. |
| `XLibur.Fonts.SixLabors` | supported | supported | Set `LoadOptions.DefaultFontEngine` at start-up. |
| `XLibur.Report` | not supported | not supported | See below. |

**Font engines.** With the SkiaSharp package referenced, `new XLWorkbook()` works in a trimmed or AOT app
with no setup. With any other engine, register it before you create a workbook, as you do without
trimming.

**Your own types.** `InsertData`, `InsertTable`, `AppendData` and `ReplaceData` read the public fields and
properties of the item type by reflection. They carry `[RequiresUnreferencedCode]` and
`[RequiresDynamicCode]`, so a trimmed or AOT app that calls them gets a warning. The trimmer can remove a
property that nothing else uses, and the column then goes missing without an error. Keep the members you
insert (for example with `[DynamicallyAccessedMembers]` on your type, or a trimmer descriptor), or insert
a `DataTable`, whose overloads do not read your types.

**`XLibur.Report`.** The template engine (Scriban) reads your data objects by reflection. In a native AOT
app the report generates without an error but the repeated rows are empty, so it is not supported. In a
trimmed app it can lose members the same way. Use `XLibur.Report` in a normal (JIT) app.

## Benchmarks

Published results are available at
[jafin.github.io/XLBench](https://jafin.github.io/XLBench/charts.html). Snapshots from 2026-12-20.

### Performance

[![XLibur benchmark results: time per operation](docs/benchmark_snapshot.jpg)](https://jafin.github.io/XLBench/charts.html)

### Memory

[![XLibur benchmark results: memory per operation](docs/benchmark_snapshot_memory.jpg)](https://jafin.github.io/XLBench/charts.html)

How XLibur's own benchmarks change from release to release (allocations and indicative timings,
measured on a GitHub runner) is in
[performance.md](https://github.com/XLibur/XLibur/blob/perf-history/docs/performance.md).

Apps that load large workbooks in a batch job or on a server can load them faster with different
garbage collector settings. See [docs/gc-settings-for-large-workbooks.md](docs/gc-settings-for-large-workbooks.md).

## Contributing

Building, testing, and developer guidelines are in [CONTRIBUTING.md](CONTRIBUTING.md).

### Features

| Feature | Documentation |
|---|---|
| Dynamic array functions (`FILTER`, `SORT`, `UNIQUE`, `SEQUENCE`, `XLOOKUP`, …) with a spill engine | [Formulas](https://xlibur.github.io/XLibur/formulas) |
| Slicers over pivot tables and tables, and pivot table timelines | [Slicers and Timelines](https://xlibur.github.io/XLibur/slicers-and-timelines) |
| A streaming, append-only writer for exports too large to hold in memory | [Streaming](https://xlibur.github.io/XLibur/streaming) |
| Workbook encryption and decryption | [Encryption](https://xlibur.github.io/XLibur/encryption) |
| Charts implemented across all 78 `XLChartType` values | [Charts](https://xlibur.github.io/XLibur/charts) |
| Threaded comments, read and written as conversations rather than flattened | [Comments and hyperlinks](https://xlibur.github.io/XLibur/comments-and-hyperlinks) |
| A swappable font engine, so you pick a license that suits you | [Fonts](https://xlibur.github.io/XLibur/fonts) |
| Report generation from `.xlsx` templates | [Report templating](https://xlibur.github.io/XLibur/report-templating) |


## Ancestory

XLibur forked [ClosedXML v0.105](https://github.com/ClosedXML/ClosedXML/). Namespaces are prefixed with `XLibur`. Surface API is *mostly* compatible, but check the docs for details.

## Migration from ClosedXML

The public API surface is largely unchanged from ClosedXML 0.105. To migrate:

1. Install `XLibur.Bundle` (see [Install](#install))
2. Replace `using ClosedXML` namespace references with `using XLibur`

**One behavioural difference: font engines.** ClosedXML bundles
[SixLabors.Fonts](https://github.com/SixLabors/Fonts) into its core assembly for text measurement
(column auto-fit, row heights, glyph metrics). XLibur keeps the core assembly free of any font
library and ships the font engine as a separate, swappable package, so you can pick one whose
license suits you.

With `XLibur.Bundle`, no code changes are needed — the [SkiaSharp](https://github.com/mono/SkiaSharp)
engine (MIT) auto-registers the first time you create a workbook, and falls back to an embedded
metric-only Calibri-compatible font so measurement works in headless environments. Installing the
bare `XLibur` package with no font engine throws an `InvalidOperationException` at the first text
measurement or picture, telling you which package to add.

To use a different engine — including SixLabors 1.x, which matches ClosedXML 0.105's behaviour
exactly — see [docs/font-architecture.md](docs/font-architecture.md) for the available packages,
their licenses, and the engine resolution order.

## License

[MIT LICENSE](LICENSE).

## Credits

ClosedXML authors who developed the core code we build on. 
[Manuel de Leon](https://github.com/mdeleone),
[Jan Havlíček](https://github.com/jahav), [Francois Botha](https://github.com/igitur),
[Aleksei Pankratev](https://github.com/Pankraty).
