# Garbage collector settings for apps that load large workbooks

XLibur builds a cell model when it loads a workbook, and nearly all of that model survives the
load. The .NET garbage collector (GC) copies surviving objects from generation 0 to generation 1
and then to generation 2. With the default settings, a large load is therefore mostly the cost
of copying cells that were just created. XLibur cannot change this from inside the library,
because the settings that control it are fixed when the process starts.

If your app loads large workbooks in a batch job, a command-line tool, a background worker or a
server, you can turn off concurrent GC or turn on server GC. In our measurement, either setting
cut load time by 11% to 20%. Interactive desktop apps should keep the defaults.

## What the settings change

The default for most apps is workstation GC with concurrent (background) collection. In that
mode the runtime keeps the generation 0 budget small, about 7.5 MB on the machine we measured.
A load that keeps 50 MB of cells alive fills that budget several times. Each collection then
promotes the cells created so far, so most cells are copied twice before the load ends.

Turning off concurrent GC, or using server GC, gives generation 0 a larger budget. A load of the
same size then completes with no collections, or with one.

## Measured effect

The fixture is the XLBench read workbook: one sheet of 50,000 rows by 15 columns, 750,000 cells.
Each process ran 3 warm-up loads and then 5 timed loads. Processes with different settings ran
alternately. The machine was an Intel i7-7820X with .NET 10.

| Setting | Run 1, median of 15 loads | Run 2, median of 20 loads | Collections per load |
|---|---:|---:|---|
| Default (concurrent workstation GC) | 891 ms | 769 ms | 5 or 6 |
| Concurrent GC off | 712 ms | 684 ms | 0 or 1 |
| Server GC | 731 ms | not run | 0 to 2 |

Run 1 shared the machine with other work, and its slowest loads took up to 2 s. Run 2 was
quieter, and half of its loads fell within 20 ms of the median. Every setting allocated the
same 55.7 MB per load. The measurement used a development build that allocates less during load
than the current release, so a release build may gain at least as much. That is an inference,
not a measurement.

Some of the saving is postponed, not removed. If your app keeps the workbook open, a later
collection still promotes its cells once. The saving is largest for an app that loads a
workbook, reads it and lets it go.

## Turn off concurrent GC

Add this property to the app's project file, not to a library project:

```xml
<PropertyGroup>
	<ConcurrentGarbageCollection>false</ConcurrentGarbageCollection>
</PropertyGroup>
```

To change an app that is already built, set `"System.GC.Concurrent": false` in the
`configProperties` section of its `runtimeconfig.json`, or set the environment variable
`DOTNET_gcConcurrent=0`.

Without concurrent GC, a full generation 2 collection stops every thread until it finishes.
A batch job does not notice the pause. An app with a user interface can freeze while it runs.

## Use server GC

Add this property to the app's project file:

```xml
<PropertyGroup>
	<ServerGarbageCollection>true</ServerGarbageCollection>
</PropertyGroup>
```

The equivalents are `"System.GC.Server": true` in `runtimeconfig.json` and the environment
variable `DOTNET_gcServer=1`. ASP.NET Core apps already use server GC by default.

Server GC can use more memory and more processor threads than workstation GC. Check the app's
memory use before you turn it on in a container with a small memory limit.

## Settings that do not help

- Setting `GCSettings.LatencyMode` to `GCLatencyMode.Batch` while the app runs made no
  difference. The load still ran 5 or 6 collections, because the generation 0 budget is chosen
  when the process starts.
- The `DOTNET_GCgen0size` environment variable also removed the collections in our
  measurement, but it is not a documented setting. Do not depend on it.
- XLibur does not change any GC setting itself. GC settings apply to the whole process, so only
  the app can choose them.

## Measure your own app

Run your real workload with and without the setting, a few times each, and compare the load
time. To see the number of collections, read `GC.CollectionCount(0)`, `GC.CollectionCount(1)`
and `GC.CollectionCount(2)` before and after a load, or watch the process with
`dotnet-counters monitor`. A load that runs no collections with the new setting is the
case this page describes.
