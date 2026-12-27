using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using XLibur.Excel.IO;
using XLibur.Utils;
using static XLibur.Excel.IO.OpenXmlConst;

namespace XLibur.Excel.Streaming;

/// <summary>
/// The shared string table of a streaming write: an append-only, insertion-ordered dictionary
/// of distinct strings.
/// </summary>
/// <remarks>
/// <para>
/// Deliberately not <see cref="SharedStringTable"/>. That one is reference counted, so ids can
/// be freed and reused, which leaves gaps that the normal save path closes with a remap
/// (<c>SaveContext.SstMap</c>) after the sheets are in memory. A streaming write cannot remap
/// anything - the index goes into cell XML that is on disk before the table is written - so ids
/// here are handed out densely and never released, and the part is emitted in that same order.
/// </para>
/// <para>
/// The entries are kept in chunks. Only the first chunk is copied as it grows to its full size, and
/// the index of buckets is made again as the table grows. A <see cref="Dictionary{TKey,TValue}"/> beside a list copies every
/// entry each time it doubles, which came to four times the memory for 50,000 texts.
/// </para>
/// </remarks>
internal sealed class StreamingSharedStringTable
{
    private const int ChunkBits = 10;
    private const int ChunkSize = 1 << ChunkBits;
    private const int ChunkMask = ChunkSize - 1;
    private const int InitialSize = 16;

    private readonly List<Entry[]> _chunks = [];

    /// <summary>One more than the id of the first entry of each bucket, or 0. The length is a power of two.</summary>
    private int[] _buckets = new int[InitialSize];

    /// <summary>
    /// Total number of cells that referenced the table, which is what the <c>count</c> attribute
    /// reports - as against <see cref="Count"/>, the number of <c>si</c> entries.
    /// </summary>
    private int _referenceCount;

    internal int Count { get; private set; }

    /// <summary>
    /// The index of a text, adding it to the table if this is its first use.
    /// </summary>
    internal int GetOrAdd(string text)
    {
        _referenceCount++;

        var hash = text.GetHashCode();
        for (var id = _buckets[hash & (_buckets.Length - 1)] - 1; id >= 0;)
        {
            ref var entry = ref EntryAt(id);
            if (entry.Hash == hash && entry.Text == text)
                return id;

            id = entry.NextPlusOne - 1;
        }

        return Add(text, hash);
    }

    private int Add(string text, int hash)
    {
        if (Count == _buckets.Length)
            GrowBuckets();

        var id = Count;
        EnsureRoomFor(id);
        Count++;

        ref var entry = ref EntryAt(id);
        entry.Text = text;
        entry.Hash = hash;
        Link(ref entry, id);
        return id;
    }

    private ref Entry EntryAt(int id) => ref _chunks[id >> ChunkBits][id & ChunkMask];

    private void Link(ref Entry entry, int id)
    {
        ref var head = ref _buckets[entry.Hash & (_buckets.Length - 1)];
        entry.NextPlusOne = head;
        head = id + 1;
    }

    private void GrowBuckets()
    {
        _buckets = new int[_buckets.Length * 2];
        for (var id = 0; id < Count; id++)
            Link(ref EntryAt(id), id);
    }

    /// <summary>The first chunk starts small and doubles, so a workbook with few texts stays small.</summary>
    private void EnsureRoomFor(int id)
    {
        if (id >> ChunkBits == _chunks.Count)
        {
            _chunks.Add(new Entry[id == 0 ? InitialSize : ChunkSize]);
            return;
        }

        var chunk = _chunks[^1];
        if ((id & ChunkMask) < chunk.Length)
            return;

        Array.Resize(ref chunk, chunk.Length * 2);
        _chunks[^1] = chunk;
    }

    internal void Write(Stream part)
    {
        using var xml = PartXmlWriter.Create(part, closeOutput: true);
        xml.WriteStartDocument();
        xml.WriteStartElement("sst", Main2006SsNs);
        // count is how many cells point at the table; uniqueCount is how many entries it holds.
        xml.WriteAttributeString("count", _referenceCount.ToString(CultureInfo.InvariantCulture));
        xml.WriteAttributeString("uniqueCount", Count.ToString(CultureInfo.InvariantCulture));

        using (var items = new SharedStringItemWriter(xml, part))
        {
            for (var id = 0; id < Count; id++)
                items.Text(EntryAt(id).Text);

            items.End();
        }

        xml.WriteEndDocument();
    }

    private struct Entry
    {
        internal string Text;

        internal int Hash;

        /// <summary>One more than the id of the next entry in the bucket, or 0.</summary>
        internal int NextPlusOne;
    }
}
