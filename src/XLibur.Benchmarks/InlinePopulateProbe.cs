using System;
using System.Diagnostics;
using System.Linq;
using XLibur.Excel;

namespace XLibur.Benchmarks;

/// <summary>
/// PROTOTYPE. The share of populate that the in-memory shared string table costs: the table calls
/// alone, against the whole populate of the same shape. <c>profile inlinepop</c>.
/// </summary>
internal static class InlinePopulateProbe
{
    private const int Rounds = 15;

    public static void Run()
    {
        var data = BenchmarkData.Create(InlineStringBenchmarks.RowCount);
        var categories = Enumerable.Range(0, 20).Select(i => $"Category {i:D2} text").ToArray();
        Console.WriteLine("shape\tpart\tmedian_ms\tmin_ms\tbytes");
        foreach (var shape in Enum.GetValues<InlineStringBenchmarks.Shape>())
        {
            Measure(shape, "populate", () => { using var wb = InlineStringBenchmarks.Populate(shape, data); });
            Measure(shape, "sst-only", () =>
            {
                var sst = new SharedStringTable();
                sst.IncreaseRef("A", false);
                sst.IncreaseRef("B", false);
                sst.IncreaseRef("C", false);
                for (var i = 0; i < data.Strings.Length; i++)
                {
                    switch (shape)
                    {
                        case InlineStringBenchmarks.Shape.Unique:
                            sst.IncreaseRef(data.Strings[i], false);
                            break;
                        case InlineStringBenchmarks.Shape.Repeated20:
                            sst.IncreaseRef(categories[i % 20], false);
                            sst.IncreaseRef(categories[(i * 7 + 3) % 20], false);
                            sst.IncreaseRef(categories[(i * 13 + 5) % 20], false);
                            break;
                        default:
                            sst.IncreaseRef(data.Strings[i], false);
                            sst.IncreaseRef(categories[i % 20], false);
                            break;
                    }
                }

                GC.KeepAlive(sst);
            });
        }
    }

    private static void Measure(InlineStringBenchmarks.Shape shape, string part, Action action)
    {
        for (var i = 0; i < 3; i++)
            action();

        var times = new double[Rounds];
        long bytes = 0;
        for (var i = 0; i < Rounds; i++)
        {
            GC.Collect();
            GC.WaitForPendingFinalizers();
            var before = GC.GetAllocatedBytesForCurrentThread();
            var sw = Stopwatch.StartNew();
            action();
            sw.Stop();
            bytes = GC.GetAllocatedBytesForCurrentThread() - before;
            times[i] = sw.Elapsed.TotalMilliseconds;
        }

        Array.Sort(times);
        Console.WriteLine($"{shape}\t{part}\t{times[Rounds / 2]:F2}\t{times[0]:F2}\t{bytes}");
    }
}
