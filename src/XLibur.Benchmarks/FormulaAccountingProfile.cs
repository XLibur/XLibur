using System;
using System.Collections;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Threading;
using XLibur.Excel;

namespace XLibur.Benchmarks;

/// <summary>
/// H1 spike: where a loaded formula cell's bytes go. <c>profile formulaacct [hold A|B|C|D|A-read]</c>.
/// </summary>
public static class FormulaAccountingProfile
{
    private const int Rows = 50_000;

    private enum ColumnO { Formula, FormulaCached, Number, Absent }

    public static void Run(string[] args)
    {
        if (args.Length > 3 && args[2] == "hold")
        {
            Hold(args[3]);
            return;
        }

        var fixtures = new (string Name, byte[] Bytes)[]
        {
            ("A formula, uncached", Build(ColumnO.Formula)),
            ("B number in col O", Build(ColumnO.Number)),
            ("C no col O", Build(ColumnO.Absent)),
            ("D formula, cached", Build(ColumnO.FormulaCached)),
        };

        Console.WriteLine("LoadOnly, 3 runs each after a warm-up; allocation is this thread's, retained is after a forced gen2.");
        var results = new Dictionary<string, (double Alloc, double Ret)>();
        foreach (var (name, bytes) in fixtures)
        {
            Measure(bytes, read: false);
            var s = Enumerable.Range(0, 3).Select(_ => Measure(bytes, read: false)).ToArray();
            var alloc = s.Select(x => x.Alloc).Order().ElementAt(1);
            var ret = s.Select(x => x.Ret).Order().ElementAt(1);
            results[name] = (alloc, ret);
            Console.WriteLine($"  {name,-22} alloc {alloc / 1048576.0,7:F2} MB [{s.Min(x => x.Alloc) / 1048576.0:F2}-{s.Max(x => x.Alloc) / 1048576.0:F2}]  retained {ret / 1048576.0,7:F2} MB [{s.Min(x => x.Ret) / 1048576.0:F2}-{s.Max(x => x.Ret) / 1048576.0:F2}]");
        }

        var a = results["A formula, uncached"];
        var b = results["B number in col O"];
        var c = results["C no col O"];
        Console.WriteLine($"  per formula cell vs number cell: alloc {(a.Alloc - b.Alloc) / Rows:F1} B, retained {(a.Ret - b.Ret) / Rows:F1} B");
        Console.WriteLine($"  per formula cell vs no cell:     alloc {(a.Alloc - c.Alloc) / Rows:F1} B, retained {(a.Ret - c.Ret) / Rows:F1} B");
        Console.WriteLine($"  per number cell in col O vs none: alloc {(b.Alloc - c.Alloc) / Rows:F1} B, retained {(b.Ret - c.Ret) / Rows:F1} B");

        // OpenAndReadAll retained, uncached and cached.
        foreach (var (name, bytes) in new[] { fixtures[0], fixtures[3] })
        {
            Measure(bytes, read: true);
            var s = Measure(bytes, read: true);
            Console.WriteLine($"  OpenAndReadAll {name,-22} alloc {s.Alloc / 1048576.0:F2} MB, retained {s.Ret / 1048576.0:F2} MB");
        }

        Console.WriteLine();
        Console.WriteLine("Component accounting on fixture A after LoadOnly, and again after OpenAndReadAll:");
        foreach (var read in new[] { false, true })
        {
            using var wb = new XLWorkbook(new MemoryStream(fixtures[0].Bytes));
            if (read)
                ReadAllBenchmarks.Read(wb, ReadAllBenchmarks.Rung.OpenAndReadAll);
            Account(wb, read ? "after OpenAndReadAll" : "after LoadOnly");
        }

        Console.WriteLine();
        Console.WriteLine($"XLCellFormula instance size (measured by allocation): {InstanceSize():F1} B");
    }

    private static double InstanceSize()
    {
        var text = "SUM(D12345:H12345)";
        var keep = new XLCellFormula[1000];
        XLCellFormula.NormalA1(text);
        var a0 = GC.GetAllocatedBytesForCurrentThread();
        for (var i = 0; i < keep.Length; i++)
            keep[i] = XLCellFormula.NormalA1(text);
        var a1 = GC.GetAllocatedBytesForCurrentThread();
        GC.KeepAlive(keep);
        return (a1 - a0) / (double)keep.Length;
    }

    private static long StringSize(string s) => Align(22 + 2L * s.Length);

    private static long Align(long n) => (n + 7) & ~7L;

    private static void Account(XLWorkbook wb, string label)
    {
        var ws = (XLWorksheet)wb.Worksheets.First();
        var fslice = ws.Internals.CellsCollection.FormulaSlice;
        var slice = Field(fslice, "_formulas")!;
        var lut = Field(slice, "_data")!;
        var buckets = (Array)Field(lut, "_buckets")!;

        long topBytes = 24 + buckets.Length * 16L;
        long bucketArrays = 0, rowArrays = 0, rowArraySlots = 0, rowsWithStorage = 0, usedSlots = 0;
        var lengths = new Dictionary<int, int>();
        foreach (var bucket in buckets)
        {
            var nodes = (Array?)Field(bucket!, "Nodes");
            if (nodes is null)
                continue;
            bucketArrays += 24 + nodes.Length * 16L;
            foreach (var rowData in nodes)
            {
                var storage = Field(rowData!, "_storage");
                if (storage is Array arr)
                {
                    rowsWithStorage++;
                    rowArrays += 24 + arr.Length * 8L;
                    rowArraySlots += arr.Length;
                    lengths[arr.Length] = lengths.GetValueOrDefault(arr.Length) + 1;
                    foreach (var x in arr)
                        if (x is not null) usedSlots++;
                }
            }
        }

        long count = 0, textBytes = 0, asts = 0, shared = 0;
        var distinctText = new HashSet<string>(ReferenceEqualityComparer.Instance);
        var distinctValue = new HashSet<string>();
        using (var e = fslice.GetForwardEnumerator(XLibur.Excel.Coordinates.Area.Full))
        {
            while (e.MoveNext())
            {
                var f = e.Current;
                count++;
                if (distinctText.Add(f.A1))
                    textBytes += StringSize(f.A1);
                distinctValue.Add(f.A1);
                if (f.HasAst) asts++;
                if (Field(f, "_shared") is not null) shared++;
            }
        }

        var inst = InstanceSize();
        Console.WriteLine($"  {label}: {count:N0} formulas, {distinctText.Count:N0} distinct A1 string objects ({distinctValue.Count:N0} distinct texts), {asts:N0} with a kept tree, {shared:N0} shared");
        Console.WriteLine($"    row arrays: {rowsWithStorage:N0} rows, {rowArraySlots:N0} slots for {usedSlots:N0} formulas, lengths {string.Join(", ", lengths.Select(kv => kv.Key + "x" + kv.Value))}");
        void Line(string what, double bytes) => Console.WriteLine($"    {what,-34} {bytes / 1048576.0,6:F2} MB  {bytes / count,6:F1} B/formula");
        Line("XLCellFormula objects", inst * count);
        Line("A1 strings", textBytes);
        Line("row arrays (XLCellFormula?[])", rowArrays);
        Line("RowData buckets + top level", bucketArrays + topBytes);
        Line("total", inst * count + textBytes + rowArrays + bucketArrays + topBytes);
    }

    private static object? Field(object o, string name)
    {
        var t = o.GetType();
        while (t is not null)
        {
            var f = t.GetField(name, BindingFlags.Instance | BindingFlags.NonPublic | BindingFlags.Public);
            if (f is not null)
                return f.GetValue(o);
            t = t.BaseType;
        }

        throw new MissingFieldException(o.GetType().FullName, name);
    }

    private static void Hold(string which)
    {
        var shape = which[0] switch { 'A' => ColumnO.Formula, 'B' => ColumnO.Number, 'C' => ColumnO.Absent, _ => ColumnO.FormulaCached };
        var bytes = Build(shape);
        using var wb = new XLWorkbook(new MemoryStream(bytes));
        if (which.EndsWith("-read", StringComparison.Ordinal))
            ReadAllBenchmarks.Read(wb, ReadAllBenchmarks.Rung.OpenAndReadAll);
        bytes = null!;
        GC.Collect();
        File.WriteAllText("pid.txt", Environment.ProcessId.ToString());
        Console.WriteLine($"holding {which}, pid {Environment.ProcessId}");
        Thread.Sleep(TimeSpan.FromMinutes(3));
        GC.KeepAlive(wb);
    }

    private static (long Alloc, long Ret) Measure(byte[] bytes, bool read)
    {
        GC.Collect();
        GC.WaitForPendingFinalizers();
        GC.Collect();
        var heap0 = GC.GetTotalMemory(forceFullCollection: true);
        var alloc0 = GC.GetAllocatedBytesForCurrentThread();
        using var wb = new XLWorkbook(new MemoryStream(bytes));
        if (read)
            ReadAllBenchmarks.Read(wb, ReadAllBenchmarks.Rung.OpenAndReadAll);
        var alloc = GC.GetAllocatedBytesForCurrentThread() - alloc0;
        var ret = GC.GetTotalMemory(forceFullCollection: true) - heap0;
        GC.KeepAlive(wb);
        return (alloc, ret);
    }

    /// <summary>ReadAllBenchmarks' fixture, with column O varied.</summary>
    private static byte[] Build(ColumnO columnO)
    {
        using var workbook = new XLWorkbook();
        var ws = workbook.AddWorksheet("Data");
#pragma warning disable S2245
        var random = new Random(42);
#pragma warning restore S2245
        var baseDate = new DateTime(2020, 1, 1, 0, 0, 0, DateTimeKind.Unspecified);
        string[] regions = { "North", "South", "East", "West", "Central" };
        string[] statuses = { "Active", "Pending", "Closed", "Review", "Draft" };
        for (var i = 0; i < Rows; i++)
        {
            var row = i + 1;
            var seed = random.Next(10000);
            ws.Cell(row, 1).Value = $"Item {i}-{seed}";
            ws.Cell(row, 2).Value = $"Cat-{i % 12}";
            ws.Cell(row, 3).Value = regions[i % regions.Length];
            ws.Cell(row, 4).Value = Math.Round(random.NextDouble() * 10000, 2);
            ws.Cell(row, 5).Value = random.Next(1, 5000);
            ws.Cell(row, 6).Value = Math.Round(random.NextDouble(), 4);
            ws.Cell(row, 7).Value = Math.Round(random.NextDouble() * 1000, 2);
            ws.Cell(row, 8).Value = random.Next(0, 100);
            ws.Cell(row, 9).Value = baseDate.AddDays(random.Next(0, 2000));
            ws.Cell(row, 10).Value = baseDate.AddDays(random.Next(0, 2000));
            ws.Cell(row, 11).Value = baseDate.AddDays(random.Next(0, 2000));
            ws.Cell(row, 12).Value = statuses[i % statuses.Length];
            ws.Cell(row, 13).Value = $"Note for row {row} with seed {seed}";
            ws.Cell(row, 14).Value = $"CODE-{seed:D5}";
            switch (columnO)
            {
                case ColumnO.Formula:
                case ColumnO.FormulaCached:
                    ws.Cell(row, 15).FormulaA1 = $"SUM(D{row}:H{row})";
                    break;
                case ColumnO.Number:
                    ws.Cell(row, 15).Value = 1234.5 + i;
                    break;
            }
        }

        using var ms = new MemoryStream();
        workbook.SaveAs(ms, new SaveOptions { EvaluateFormulasBeforeSaving = columnO == ColumnO.FormulaCached });
        return ms.ToArray();
    }
}
