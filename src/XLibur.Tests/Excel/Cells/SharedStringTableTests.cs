using System;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using XLibur.Excel;
using System.Threading.Tasks;
using TUnit.Assertions.Enums;
using XLibur.Tests.Utils;

namespace XLibur.Tests.Excel.Cells;

public class SharedStringTableTests
{
    [Test]
    public async Task SameStringIsNotStoredTwice()
    {
        using var wb = new XLWorkbook();
        var ws1 = wb.AddWorksheet();
        var ws2 = wb.AddWorksheet();
        const string txt1 = "Hello";
        var txt2 = new StringBuilder("Hel").Append("lo").ToString();
        await Assert.That(txt2).IsNotSameReferenceAs(txt1);

        ws1.Cell(1, 1).Value = txt1;
        ws2.Cell(1, 1).Value = txt2;

        await Assert.That(ws2.Cell(1, 1).Value.GetText()).IsSameReferenceAs(ws1.Cell(1, 1).Value.GetText());
    }

    [Test]
    public async Task CanAccessTextThroughId()
    {
        var sst = new SharedStringTable();
        var id = sst.IncreaseRef("test", false);
        await Assert.That(sst[id]).IsEqualTo("test");
        await Assert.That(sst.Count).IsEqualTo(1);
    }

    [Test]
    [Arguments(1023)]
    [Arguments(1024)]
    [Arguments(1025)]
    [Arguments(5000)]
    public async Task ManyTextsKeepTheirIdsAndReuseFreedOnes(int count)
    {
        var sst = new SharedStringTable();
        var ids = Enumerable.Range(0, count).Select(i => sst.IncreaseRef($"text {i}", false)).ToArray();

        var texts = ids.Select(id => sst[id]).ToArray();
        await Assert.That(texts.SequenceEqual(Enumerable.Range(0, count).Select(i => $"text {i}"))).IsTrue();

        var last = ids[count - 1];
        sst.DecreaseRef(last);
        await Assert.That(sst.Count).IsEqualTo(count - 1);
        await Assert.That(sst.GetConsecutiveMap()[last]).IsEqualTo(-1);
        await Assert.That(sst.IncreaseRef("reused", false)).IsEqualTo(last);
        await Assert.That(sst[last]).IsEqualTo("reused");
        await Assert.That(sst.IncreaseRef("text 0", false)).IsEqualTo(ids[0]);
        await Assert.That(() => sst[count]).Throws<ArgumentOutOfRangeException>();
    }

    [Test]
    public async Task TextsWithoutReferenceAreRemoved()
    {
        var sst = new SharedStringTable();
        var id = sst.IncreaseRef("test", false);
        sst.DecreaseRef(id);

        await Assert.That(sst.Count).IsEqualTo(0);
        var ex = await Assert.That(() => _ = sst[id]).Throws<ArgumentException>();
        await Assert.That(ex!.Message).IsEqualTo("Id 0 has no text.");
    }

    [Test]
    public async Task TextReferencedByMultipleThingsIsNotFreedUntilAllAreRelease()
    {
        const string text = "test";
        var sst = new SharedStringTable();
        var id = sst.IncreaseRef(text, false);

        sst.IncreaseRef(text, false);
        await Assert.That(sst[id]).IsEqualTo(text);
        await Assert.That(sst.Count).IsEqualTo(1);

        sst.DecreaseRef(id);
        await Assert.That(sst[id]).IsEqualTo(text);
        await Assert.That(sst.Count).IsEqualTo(1);

        sst.IncreaseRef(text, false);
        await Assert.That(sst[id]).IsEqualTo(text);
        await Assert.That(sst.Count).IsEqualTo(1);

        sst.DecreaseRef(id);
        await Assert.That(sst[id]).IsEqualTo(text);
        await Assert.That(sst.Count).IsEqualTo(1);

        sst.DecreaseRef(id);
        await Assert.That(() => _ = sst[id]).Throws<ArgumentException>();
    }

    [Test]
    public async Task FreedIdCanBeReusedForDifferentText()
    {
        var sst = new SharedStringTable();
        sst.IncreaseRef("zero", false);
        var originalId = sst.IncreaseRef("original", false);
        var laterId = sst.IncreaseRef("two", false);

        await Assert.That(laterId).IsGreaterThan(originalId);

        sst.DecreaseRef(originalId);
        await Assert.That(() => _ = sst[originalId]).Throws<ArgumentException>();

        var replacementId = sst.IncreaseRef("replacement", false);
        await Assert.That(replacementId).IsEqualTo(originalId);
        await Assert.That(sst[replacementId]).IsEqualTo("replacement");
    }

    [Test]
    public async Task Texts_added_and_freed_in_any_order_keep_one_id_each()
    {
        var sst = new SharedStringTable();
        var model = new System.Collections.Generic.Dictionary<(string Text, bool Inline), (int Id, int Refs)>();
        var random = new Random(7);
        var mismatches = 0;
        for (var step = 0; step < 40_000; step++)
        {
            if (step == 20_000)
                sst.TrimExcess();

            var key = ($"t{random.Next(3_000)}", random.Next(4) == 0);
            if (random.Next(3) > 0 || !model.TryGetValue(key, out var known))
            {
                var id = sst.IncreaseRef(key.Item1, key.Item2);
                var refs = 1;
                if (model.TryGetValue(key, out var existing))
                {
                    if (existing.Id != id)
                        mismatches++;
                    refs = existing.Refs + 1;
                }

                model[key] = (id, refs);
            }
            else
            {
                sst.DecreaseRef(known.Id);
                if (known.Refs == 1)
                    model.Remove(key);
                else
                    model[key] = (known.Id, known.Refs - 1);
            }
        }

        await Assert.That(mismatches).IsEqualTo(0);
        await Assert.That(sst.Count).IsEqualTo(model.Count);
        await Assert.That(model.Values.Select(v => v.Id).Distinct().Count()).IsEqualTo(model.Count);
        foreach (var ((text, _), (id, _)) in model)
            await Assert.That(sst[id]).IsEqualTo(text);
    }

    [Test]
    public async Task Two_texts_with_the_same_hash_get_an_id_each()
    {
        var (first, second) = FindTwoTextsWithTheSameHash();
        await Assert.That(second.GetHashCode()).IsEqualTo(first.GetHashCode());
        await Assert.That(second).IsNotEqualTo(first);

        var sst = new SharedStringTable();
        var firstId = sst.IncreaseRef(first, false);
        var secondId = sst.IncreaseRef(second, false);

        await Assert.That(secondId).IsNotEqualTo(firstId);
        await Assert.That(sst.IncreaseRef(first, false)).IsEqualTo(firstId);
        await Assert.That(sst.IncreaseRef(second, false)).IsEqualTo(secondId);
        await Assert.That(sst[firstId]).IsEqualTo(first);
        await Assert.That(sst[secondId]).IsEqualTo(second);
    }

    /// <summary>
    /// String hashes are randomized per process, so no pair can be hardcoded. Among 2,000,000
    /// texts the first shared hash turns up after about 80,000 on average.
    /// </summary>
    private static (string First, string Second) FindTwoTextsWithTheSameHash()
    {
        var textByHash = new System.Collections.Generic.Dictionary<int, string>();
        for (var i = 0; i < 2_000_000; i++)
        {
            var text = $"c{i}";
            if (!textByHash.TryAdd(text.GetHashCode(), text))
                return (textByHash[text.GetHashCode()], text);
        }

        throw new InvalidOperationException("No two of the texts searched share a hash.");
    }

    [Test]
    public async Task Texts_added_after_a_trim_that_follows_many_frees_keep_one_id_each()
    {
        var sst = new SharedStringTable();
        var kept = Enumerable.Range(0, 1_000).Select(i => sst.IncreaseRef($"t{i}", false)).ToArray();
        for (var i = 0; i < 990; i++)
            sst.DecreaseRef(kept[i]);

        sst.TrimExcess();
        var added = Enumerable.Range(0, 2_000).Select(i => sst.IncreaseRef($"n{i}", false)).ToArray();

        await Assert.That(sst.Count).IsEqualTo(2_010);
        for (var i = 990; i < kept.Length; i++)
        {
            await Assert.That(sst.IncreaseRef($"t{i}", false)).IsEqualTo(kept[i]);
            await Assert.That(sst[kept[i]]).IsEqualTo($"t{i}");
        }

        for (var i = 0; i < added.Length; i++)
        {
            await Assert.That(sst.IncreaseRef($"n{i}", false)).IsEqualTo(added[i]);
            await Assert.That(sst[added[i]]).IsEqualTo($"n{i}");
        }
    }

    [Test]
    public async Task Adding_many_texts_allocates_the_table_and_its_index_once_per_text()
    {
        const int textCount = 20_000;
        const int ceilingBytesPerText = 150;
        var texts = Enumerable.Range(0, textCount).Select(i => $"Item {i}").ToArray();
        var sst = new SharedStringTable();

        var before = GC.GetAllocatedBytesForCurrentThread();
        foreach (var text in texts)
            sst.IncreaseRef(text, false);
        var allocated = GC.GetAllocatedBytesForCurrentThread() - before;

        await Assert.That(allocated / textCount).IsLessThanOrEqualTo(ceilingBytesPerText);
    }

    [Test]
    public async Task Texts_loaded_from_a_file_are_mapped_in_the_file_order_before_new_texts()
    {
        var sst = new SharedStringTable();
        var b = sst.IncreaseRef("b", false);
        var a = sst.IncreaseRef("a", false);
        sst.RecordFileIndex(b, 1);
        sst.RecordFileIndex(a, 0);
        var added = sst.IncreaseRef("added", false);

        var map = sst.GetConsecutiveMap();

        await Assert.That(map[a]).IsEqualTo(0);
        await Assert.That(map[b]).IsEqualTo(1);
        await Assert.That(map[added]).IsEqualTo(2);
    }

    [Test]
    public async Task A_freed_text_forgets_its_file_index()
    {
        var sst = new SharedStringTable();
        var a = sst.IncreaseRef("a", false);
        var b = sst.IncreaseRef("b", false);
        sst.RecordFileIndex(a, 0);
        sst.RecordFileIndex(b, 1);

        sst.DecreaseRef(a);
        var replacement = sst.IncreaseRef("replacement", false);
        await Assert.That(replacement).IsEqualTo(a);

        var map = sst.GetConsecutiveMap();

        await Assert.That(map[b]).IsEqualTo(0);
        await Assert.That(map[replacement]).IsEqualTo(1);
    }

    [Test]
    public async Task A_text_the_file_lists_twice_keeps_its_first_index()
    {
        var sst = new SharedStringTable();
        var later = sst.IncreaseRef("later", false);
        var twice = sst.IncreaseRef("twice", false);
        sst.RecordFileIndex(later, 2);
        sst.RecordFileIndex(twice, 3);
        sst.RecordFileIndex(twice, 1);

        var map = sst.GetConsecutiveMap();

        await Assert.That(map[twice]).IsEqualTo(0);
        await Assert.That(map[later]).IsEqualTo(1);
    }

    [Test]
    public async Task Cells_that_repeat_a_file_item_share_its_text_and_count_a_reference_each()
    {
        var sst = new SharedStringTable();
        sst.BeginLoad(3);
        var first = sst.IncreaseRefForFileText("a", 0);
        var repeat = sst.IncreaseRefForFileText("a", 0);
        var listedTwice = sst.IncreaseRefForFileText(new StringBuilder("a").ToString(), 2);
        var other = sst.IncreaseRefForFileText("b", 1);
        sst.TrimExcess();

        await Assert.That(repeat).IsEqualTo(first);
        await Assert.That(listedTwice).IsEqualTo(first);
        await Assert.That(sst.Count).IsEqualTo(2);
        await Assert.That(sst.GetConsecutiveMap()[first]).IsEqualTo(0);
        await Assert.That(sst.GetConsecutiveMap()[other]).IsEqualTo(1);

        sst.DecreaseRef(first);
        sst.DecreaseRef(first);
        await Assert.That(sst[first]).IsEqualTo("a");
        sst.DecreaseRef(first);
        await Assert.That(sst.Count).IsEqualTo(1);
    }

    [Test]
    public async Task A_shared_string_table_larger_than_its_first_buffer_loads_every_text()
    {
        // XLibur writes no uniqueCount, so the reader grows its buffer as it reads.
        const int texts = 5000;
        using var saved = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet();
            for (var i = 0; i < texts; i++)
            {
                ws.Cell(i + 1, 1).Value = $"text {i}";
                ws.Cell(i + 1, 2).Value = $"text {i}";
            }

            wb.SaveAs(saved);
        }

        using var loaded = new XLWorkbook(new MemoryStream(saved.ToArray()));
        var sheet = loaded.Worksheet(1);
        for (var i = 0; i < texts; i++)
        {
            await Assert.That(sheet.Cell(i + 1, 1).GetText()).IsEqualTo($"text {i}");
            await Assert.That(sheet.Cell(i + 1, 2).GetText()).IsEqualTo($"text {i}");
        }

        await Assert.That(loaded.SharedStringTable.Count).IsEqualTo(texts);
    }

    [Test]
    public async Task Inline_and_unused_texts_are_not_mapped_whatever_their_file_index()
    {
        var sst = new SharedStringTable();
        var inline = sst.IncreaseRef("inline", true);
        var freed = sst.IncreaseRef("freed", false);
        var kept = sst.IncreaseRef("kept", false);
        sst.RecordFileIndex(kept, 5);
        sst.DecreaseRef(freed);

        var map = sst.GetConsecutiveMap();

        await Assert.That(map[inline]).IsEqualTo(-1);
        await Assert.That(map[freed]).IsEqualTo(-1);
        await Assert.That(map[kept]).IsEqualTo(0);
    }

    [Test]
    public async Task A_loaded_workbook_saves_its_shared_strings_at_the_indices_the_file_had()
    {
        // XLibur would write the strings in the order the cells first use them: plain, rich, other.
        // The file lists them in another order, as Excel's table often does.
        using var package = SaveWorkbookWithThreeStrings();
        using var reordered = ReorderSharedStrings(package, newOrder: [2, 0, 1]);
        var fileStrings = SharedStringItems(reordered);
        var fileCells = StringCellIndices(reordered);

        using var saved = new MemoryStream();
        using (var wb = new XLWorkbook(reordered))
            wb.SaveAs(saved);

        await Assert.That(SharedStringItems(saved)).IsEquivalentTo(fileStrings, CollectionOrdering.Matching);
        await Assert.That(StringCellIndices(saved)).IsEquivalentTo(fileCells, CollectionOrdering.Matching);
    }

    [Test]
    public async Task A_text_added_after_the_load_is_written_after_the_texts_of_the_file()
    {
        using var package = SaveWorkbookWithThreeStrings();
        using var reordered = ReorderSharedStrings(package, newOrder: [2, 0, 1]);
        var fileStrings = SharedStringItems(reordered);

        using var saved = new MemoryStream();
        using (var wb = new XLWorkbook(reordered))
        {
            wb.Worksheet(1).Cell("A5").Value = "added";
            wb.SaveAs(saved);
        }

        var savedStrings = SharedStringItems(saved);
        await Assert.That(savedStrings.Length).IsEqualTo(fileStrings.Length + 1);
        await Assert.That(savedStrings[..fileStrings.Length]).IsEquivalentTo(fileStrings, CollectionOrdering.Matching);
        await Assert.That(savedStrings[^1]).IsEqualTo("<si><t>added</t></si>");

        using var reloaded = new XLWorkbook(saved);
        await Assert.That(reloaded.Worksheet(1).Cell("A1").GetText()).IsEqualTo("plain");
        await Assert.That(reloaded.Worksheet(1).Cell("A2").GetRichText().Text).IsEqualTo("rich text");
        await Assert.That(reloaded.Worksheet(1).Cell("A3").GetText()).IsEqualTo("other");
        await Assert.That(reloaded.Worksheet(1).Cell("A5").GetText()).IsEqualTo("added");
    }

    private static MemoryStream SaveWorkbookWithThreeStrings()
    {
        var output = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet("Data");
            ws.Cell("A1").Value = "plain";
            var rich = ws.Cell("A2").CreateRichText();
            rich.AddText("rich ").SetBold();
            rich.AddText("text");
            ws.Cell("A3").Value = "other";
            ws.Cell("A4").Value = "plain";
            wb.SaveAs(output);
        }

        output.Position = 0;
        return output;
    }

    /// <summary>
    /// A copy of <paramref name="package"/> whose shared-string item <c>i</c> is the original item
    /// <c>newOrder[i]</c>, with every shared-string cell renumbered to match.
    /// </summary>
    private static MemoryStream ReorderSharedStrings(MemoryStream package, int[] newOrder)
    {
        var items = SharedStringItems(package);
        if (items.Length != newOrder.Length)
            throw new InvalidOperationException($"The package has {items.Length} shared strings, not {newOrder.Length}.");

        var copy = new MemoryStream();
        copy.Write(package.GetBuffer(), 0, (int)package.Length);

        copy.RewritePart(SharedStringsPart, xml =>
        {
            var start = xml.IndexOf("<si>", StringComparison.Ordinal);
            var end = xml.LastIndexOf("</si>", StringComparison.Ordinal) + "</si>".Length;
            return xml[..start] + string.Concat(newOrder.Select(i => items[i])) + xml[end..];
        });

        var newIndexOf = new int[newOrder.Length];
        for (var i = 0; i < newOrder.Length; i++)
            newIndexOf[newOrder[i]] = i;

        copy.RewriteSheet1(xml => StringCellValue.Replace(xml,
            m => m.Groups["open"].Value + newIndexOf[int.Parse(m.Groups["index"].Value)] + m.Groups["close"].Value));

        copy.Position = 0;
        return copy;
    }

    private const string SharedStringsPart = "xl/sharedStrings.xml";

    private static readonly Regex SharedStringItem = new("<si>.*?</si>", RegexOptions.Singleline);

    private static readonly Regex StringCellValue =
        new("(?<open><c r=\"(?<ref>[A-Z]+[0-9]+)\"[^>]*t=\"s\"[^>]*><v>)(?<index>[0-9]+)(?<close></v>)");

    private static string[] SharedStringItems(Stream package) =>
        SharedStringItem.Matches(package.ReadPart(SharedStringsPart)).Select(m => m.Value).ToArray();

    private static string[] StringCellIndices(Stream package) =>
        StringCellValue.Matches(package.Sheet1Xml())
            .Select(m => m.Groups["ref"].Value + "=" + m.Groups["index"].Value)
            .ToArray();

    [Test]
    public async Task DereferencingFreedIdThrows()
    {
        var sst = new SharedStringTable();
        var id = sst.IncreaseRef("test", false);
        sst.DecreaseRef(id);
        await Assert.That(() => sst.DecreaseRef(id)).Throws<InvalidOperationException>();
    }

    [Test]
    public async Task StringItem_without_text_is_loaded_as_empty_text()
    {
        // PR#2218: A text cell that references self-closed <si/> tag in SST is loaded without
        // an error and is loaded as type TEXT. Although it's not very common, an empty string is
        // a valid value of a cell.
        await TestHelper.LoadAndAssert(async (_, ws) =>
        {
            // Check that type is an empty string, just like in Excel.
            await Assert.That(ws.Evaluate("TYPE(B2)")).IsEqualTo(2);
            await Assert.That(ws.Cell("B2").GetText()).IsEmpty();
        }, @"Other\Cells\EmptySi.xlsx");
    }

    [Test]
    public async Task Empty_text_is_written_and_loaded_to_sst()
    {
        await TestHelper.CreateSaveLoadAssert(
            (_, ws) =>
            {
                ws.Cell("A1").Value = "Empty text cell (B1):";
                ws.Cell("B1").Value = string.Empty;

                ws.Cell("A2").Value = "Empty rich text";
                ws.Cell("B2").CreateRichText().AddText(string.Empty);
            },
            async (_, ws) =>
            {
                await Assert.That(ws.Cell("B1").CachedValue).IsEqualTo("");
                await Assert.That(ws.Cell("B2").GetRichText().Text).IsEqualTo("");
            },
            @"Other\Cells\EmptyText.xlsx");
    }
}
