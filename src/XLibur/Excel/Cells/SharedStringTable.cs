using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Numerics;
using XLibur.Excel.RichText;

namespace XLibur.Excel;

/// <summary>
/// A class that holds all texts in a workbook. Each text can be either a simple
/// <c>string</c> or a <see cref="XLImmutableRichText"/>.
/// </summary>
internal sealed class SharedStringTable
{
    /// <summary>
    /// Table of <c>Id</c> to text. Some ids are empty (<c>entry.RefCount = 0</c>) and
    /// are tracked in <see cref="_freeIds"/>.
    /// </summary>
    private readonly EntryTable _table = new();

    /// <summary>
    /// List of indexes in <see cref="_table"/> that are unused.
    /// </summary>
    private readonly List<int> _freeIds = new();

    private int[] _buckets = [];

    private Link[] _links = [];

    private int _bucketShift;

    /// <summary>
    /// Set when a cell was loaded from the file's shared string table without its text recording
    /// the index the cell used. See <see cref="MarkFileIndicesIncomplete"/>.
    /// </summary>
    private bool _fileIndicesIncomplete;

    /// <summary>
    /// While a workbook loads, slot i holds one more than the id of the text loaded from item i of
    /// the file's shared string table, or 0 before a cell has used item i. See
    /// <see cref="IncreaseRefForFileText"/>. Null once the load ends.
    /// </summary>
    private int[]? _idsByFileIndex;

    /// <summary>
    /// Number of texts the table holds reference to.
    /// </summary>
    internal int Count => _table.Count - _freeIds.Count;

    /// <summary>
    /// Release all entries so the memory can be reclaimed by GC.
    /// Called from <see cref="XLWorkbook.Dispose()"/>.
    /// </summary>
    internal void Clear()
    {
        _table.Clear();
        _freeIds.Clear();
        _buckets = [];
        _links = [];
    }

    /// <summary>
    /// Prepares the table for a load whose file lists <paramref name="fileTextCount"/> shared
    /// texts: pre-sizes its index for them, and starts the map <see cref="IncreaseRefForFileText"/> keeps.
    /// <see cref="TrimExcess"/> ends the load.
    /// </summary>
    internal void BeginLoad(int fileTextCount)
    {
        if (fileTextCount > _links.Length)
            ResizeIndex(fileTextCount);
        _idsByFileIndex = new int[fileTextCount];
    }

    /// <summary>
    /// Release excess capacity from internal collections after bulk loading is complete.
    /// </summary>
    internal void TrimExcess()
    {
        _idsByFileIndex = null;
        ResizeIndex(_table.Count);
        _freeIds.TrimExcess();
    }

    /// <summary>
    /// Get a string for specified id. Doesn't matter if it is a plain text or a rich text. In both cases, return text.
    /// </summary>
    internal string this[int id]
    {
        get
        {
            var potentialText = _table[id].Text.Value;
            if (potentialText is string text)
                return text;

            if (potentialText is XLImmutableRichText richText)
                return richText.Text;

            throw new ArgumentException($"Id {id} has no text.");
        }
    }

    /// <summary>
    /// The principle is that every entry is a text, but only some are rich text.
    /// This tries to get a rich text if it is one. If it is just plain text, return null.
    /// </summary>
    internal XLImmutableRichText? GetRichText(int id)
    {
        var text = _table[id].Text.Value;
        if (text is null)
            throw new ArgumentException($"Id {id} has no text.");

        return text as XLImmutableRichText;
    }

    /// <summary>
    /// Get id for a text and increase the number of references to the text by one.
    /// </summary>
    /// <returns>ID of a text in the SST.</returns>
    internal int IncreaseRef(string text, bool inline) => IncreaseTextRef(new Text(text, inline));

    /// <inheritdoc cref="IncreaseRef(string, bool)"/>
    internal int IncreaseRef(XLImmutableRichText text, bool inline) => IncreaseTextRef(new Text(text, inline));

    /// <summary>
    /// Decrease the reference count of a text and free if necessary.
    /// </summary>
    internal void DecreaseRef(int id)
    {
        var entry = _table[id];
        if (entry.Text.Value is null)
            throw new InvalidOperationException("Trying to release a text that doesn't have a reference.");

        if (entry.RefCount > 1)
        {
            _table[id] = new Entry(entry.Text, entry.RefCount - 1, entry.FileIndex);
            return;
        }

        UnlinkId(id);

        // A freed entry forgets its file index with its text: the id may be reused for another text.
        _table[id] = new Entry(Text.Empty, 0);
        _freeIds.Add(id);
    }

    /// <summary>
    /// <see cref="IncreaseRef(string, bool)"/> then <see cref="RecordFileIndex"/> for a shared text
    /// a cell loaded from item <paramref name="fileIndex"/> of the file's shared string table.
    /// </summary>
    /// <remarks>
    /// Cells repeat file items: in a typical export most text cells name an item an earlier cell
    /// named. Such a cell takes the id that earlier cell got, without hashing the text again, when
    /// the entry still holds that text loaded from that item. Then both calls would only have added
    /// one reference. Any other cell takes the general path.
    /// </remarks>
    internal int IncreaseRefForFileText(string text, int fileIndex)
    {
        var ids = _idsByFileIndex;
        if (ids is not null && (uint)fileIndex < (uint)ids.Length && ids[fileIndex] > 0)
        {
            var known = ids[fileIndex] - 1;
            var entry = _table[known];
            if (entry.FileIndex == fileIndex && !entry.Text.Inline && entry.Text.Value is string loaded
                && string.Equals(loaded, text))
            {
                _table[known] = new Entry(entry.Text, entry.RefCount + 1, entry.FileIndex);
                return known;
            }
        }

        var id = IncreaseRef(text, inline: false);
        RecordFileIndex(id, fileIndex);
        if (ids is not null && (uint)fileIndex < (uint)ids.Length)
            ids[fileIndex] = id + 1;

        return id;
    }

    /// <summary>
    /// Record that the text with <paramref name="id"/> was loaded from item
    /// <paramref name="fileIndex"/> of the file's shared string table, so a save writes it back at
    /// the same place (see <see cref="GetConsecutiveMap"/>). A text the file lists more than once
    /// keeps the lowest index.
    /// </summary>
    internal void RecordFileIndex(int id, int fileIndex)
    {
        var entry = _table[id];

        // Cells used two indices for one text. Whichever the text keeps, the cells that used the
        // other name an index the save does not write the text at.
        if (entry.FileIndex != Entry.NoFileIndex && entry.FileIndex != fileIndex)
            _fileIndicesIncomplete = true;

        if (entry.FileIndex == Entry.NoFileIndex || fileIndex < entry.FileIndex)
            _table[id] = new Entry(entry.Text, entry.RefCount, fileIndex);
    }

    /// <summary>
    /// Records that a cell was loaded from the file's shared string table, but its text does not
    /// record the index the cell used: the index was out of range, or the text was kept inline.
    /// </summary>
    internal void MarkFileIndicesIncomplete() => _fileIndicesIncomplete = true;

    /// <summary>
    /// Records that a save wrote each text at the index <paramref name="map"/> (from
    /// <see cref="GetConsecutiveMap"/>) gave it, once the destination of that save is the source of
    /// the next one. The next save then starts from that file, not the one the workbook was loaded
    /// from (#719).
    /// </summary>
    /// <remarks>
    /// Every cell that save wrote names its text by <paramref name="map"/>. So does every cell it kept
    /// as the file had it: it kept cells only when the map wrote each text at its file index
    /// (<see cref="WritesTextsAtFileIndices"/>). The indices are complete again whichever way.
    /// </remarks>
    internal void RecordSavedIndices(int[] map)
    {
        for (var i = 0; i < _table.Count; i++)
        {
            var entry = _table[i];
            var fileIndex = IsShared(entry) && i < map.Length ? map[i] : Entry.NoFileIndex;
            if (entry.FileIndex != fileIndex)
                _table[i] = new Entry(entry.Text, entry.RefCount, fileIndex);
        }

        _fileIndicesIncomplete = false;
    }

    /// <summary>
    /// Does <paramref name="map"/> (from <see cref="GetConsecutiveMap"/>) write every text at the
    /// index each cell loaded it from? Only then can a save keep cells as the file had them.
    /// </summary>
    /// <remarks>
    /// Not when a cell's index was not recorded (<see cref="MarkFileIndicesIncomplete"/>), nor when
    /// any text moved: that happens when the file listed a text no cell uses ahead of others, or a
    /// cell edit since the load left a file text unused.
    /// </remarks>
    internal bool WritesTextsAtFileIndices(int[] map)
    {
        if (_fileIndicesIncomplete)
            return false;

        for (var i = 0; i < _table.Count; i++)
        {
            var entry = _table[i];
            if (IsShared(entry) && entry.FileIndex != Entry.NoFileIndex && map[i] != entry.FileIndex)
                return false;
        }

        return true;
    }

    /// <summary>
    /// Get a map that takes the actual string id and returns a continuous sequence (i.e., no gaps).
    /// If an id is free (no ref count), the id is mapped to -1.
    /// </summary>
    /// <remarks>
    /// Texts loaded from a file come first, in the order the file listed them, and every other text
    /// follows in id order. So a workbook saved without changing its texts writes each at the index
    /// the file had, and its cells keep the indices they were loaded with. Mapping in id order alone
    /// would write the texts in the order the cells first used them, which is not the order of a
    /// table Excel wrote. The indices shift only where the file listed a text that no cell uses, or
    /// listed one text twice, because neither is written again.
    /// </remarks>
    internal int[] GetConsecutiveMap()
    {
        var map = new int[_table.Count];
        Array.Fill(map, -1);

        var mappedStringId = 0;
        foreach (var id in GetIdsByFileIndex())
        {
            if (id >= 0)
                map[id] = mappedStringId++;
        }

        for (var i = 0; i < _table.Count; i++)
        {
            if (map[i] < 0 && IsShared(_table[i]))
                map[i] = mappedStringId++;
        }

        return map;
    }

    /// <summary>
    /// Slot i holds the id of the first shared text loaded from file item i, or -1.
    /// </summary>
    private int[] GetIdsByFileIndex()
    {
        var maxFileIndex = Entry.NoFileIndex;
        for (var i = 0; i < _table.Count; i++)
        {
            var entry = _table[i];
            if (IsShared(entry) && entry.FileIndex > maxFileIndex)
                maxFileIndex = entry.FileIndex;
        }

        var byFileIndex = maxFileIndex >= 0 ? new int[maxFileIndex + 1] : [];
        Array.Fill(byFileIndex, -1);

        for (var i = 0; i < _table.Count; i++)
        {
            var entry = _table[i];
            if (IsShared(entry) && entry.FileIndex != Entry.NoFileIndex && byFileIndex[entry.FileIndex] < 0)
                byFileIndex[entry.FileIndex] = i;
        }

        return byFileIndex;
    }

    /// <summary>
    /// The font of the phonetic properties of every text in use, shared or inline, in id order.
    /// A font is listed once for each text that has it.
    /// </summary>
    /// <remarks>
    /// The styles part registers these fonts, so a text's <c>phoneticPr/@fontId</c> can name its
    /// font when the shared strings and the worksheets are written after it (#801).
    /// </remarks>
    internal IEnumerable<XLFontValue> GetPhoneticFonts()
    {
        for (var i = 0; i < _table.Count; i++)
        {
            var entry = _table[i];
            if (entry.RefCount > 0 && entry.Text.Value is XLImmutableRichText { PhoneticsProperties: { } properties })
                yield return properties.Font;
        }
    }

    private static bool IsShared(Entry entry) =>
        entry.RefCount > 0 && // Only used entry can be written to sst
        !entry.Text.Inline; // Inline texts shouldn't be written to sst

    private int IncreaseTextRef(Text text)
    {
        var hash = text.GetHashCode();
        var id = FindId(text, hash);
        if (id < 0)
        {
            id = AddText(text);
            LinkId(id, hash);
            return id;
        }

        var entry = _table[id];
        _table[id] = new Entry(entry.Text, entry.RefCount + 1, entry.FileIndex);
        return id;
    }

    private int FindId(Text text, int hash)
    {
        if (_buckets.Length == 0)
            return -1;

        var walked = 0;
        for (var id = _buckets[BucketOf(hash)] - 1; id >= 0; id = _links[id].NextPlusOne - 1)
        {
            if (_links[id].Hash == hash && _table[id].Text.Equals(text))
                return id;

            if (++walked > _links.Length)
                throw ChainLoops();
        }

        return -1;
    }

    /// <summary>
    /// A chain that walks past every id has looped. Every walk of a chain throws this rather than
    /// loop forever, as <see cref="Dictionary{TKey,TValue}"/> does when concurrent writes corrupt it.
    /// </summary>
    private static InvalidOperationException ChainLoops() =>
        new("The shared string index has a loop. A workbook must not be changed from two threads at once.");

    private void LinkId(int id, int hash)
    {
        if (id >= _links.Length)
            ResizeIndex(Math.Max(4, _links.Length * 2));

        ref var head = ref _buckets[BucketOf(hash)];
        _links[id] = new Link { Hash = hash, NextPlusOne = head };
        head = id + 1;
    }

    private void UnlinkId(int id)
    {
        ref var next = ref _buckets[BucketOf(_links[id].Hash)];
        var walked = 0;
        while (next - 1 != id)
        {
            next = ref _links[next - 1].NextPlusOne;
            if (++walked > _links.Length)
                throw ChainLoops();
        }

        next = _links[id].NextPlusOne;
    }

    private void ResizeIndex(int capacity)
    {
        var oldBuckets = _buckets;
        var oldLinks = _links;
        var bucketCount = (int)BitOperations.RoundUpToPowerOf2((uint)Math.Max(capacity, 2));
        _buckets = new int[bucketCount];
        _links = new Link[capacity];
        _bucketShift = 32 - BitOperations.Log2((uint)bucketCount);

        var walked = 0;
        foreach (var head in oldBuckets)
        {
            for (var id = head - 1; id >= 0; id = oldLinks[id].NextPlusOne - 1)
            {
                if (++walked > oldLinks.Length)
                    throw ChainLoops();

                LinkId(id, oldLinks[id].Hash);
            }
        }
    }

    private const uint FibonacciMultiplier = 2654435769u;

    private int BucketOf(int hash) => (int)(((uint)hash * FibonacciMultiplier) >> _bucketShift);

    private int AddText(Text text)
    {
        if (_freeIds.Count > 0)
        {
            // List only changes size, not underlaying array, if last element is removed.
            var lastIndex = _freeIds.Count - 1;
            var id = _freeIds[lastIndex];
            _freeIds.RemoveAt(lastIndex);
            _table[id] = new Entry(text, 1);
            return id;
        }

        var lastTableIndex = _table.Count;
        _table.Add(new Entry(text, 1));
        return lastTableIndex;
    }

    /// <summary>
    /// A struct to hold a text. It also needs a flag for inline/shared, because they have to be different
    /// in the table. If there was no inline/shared flag, there would be no way to easily determine whether
    /// a text should be written to sst or it should be inlined.
    /// </summary>
    [DebuggerDisplay("{Value} (Shared:{!Inline})")]
    private readonly struct Text : IEquatable<Text>
    {
        internal static readonly Text Empty = new(null, false);

        /// <summary>
        /// Either a <c>string</c>, <c>XLImmutableRichText</c> or null if <c><see cref="Entry.RefCount"/> == 0</c>.
        /// </summary>
        internal readonly object? Value;

        /// <summary>
        /// Must be as flag for inline string, so the default value is false => ShareString is true by default
        /// </summary>
        internal readonly bool Inline;

        internal Text(object? value, bool inline)
        {
            Value = value;
            Inline = inline;
        }

        public override bool Equals(object? obj) => obj is Text other && Equals(other);

        public bool Equals(Text other) => Equals(Value, other.Value) && Inline == other.Inline;

        public override int GetHashCode()
        {
            unchecked
            {
                return ((Value is not null ? Value.GetHashCode() : 0) * 397) ^ Inline.GetHashCode();
            }
        }
    }

    private struct Link
    {
        internal int Hash;

        internal int NextPlusOne;
    }

    /// <summary>
    /// A list of entries that grows a chunk at a time once it is past its first chunk, so a large
    /// table is not copied as it grows and its arrays stay out of the large object heap.
    /// </summary>
    private sealed class EntryTable
    {
        private const int ChunkBits = 10;
        private const int ChunkSize = 1 << ChunkBits;
        private const int ChunkMask = ChunkSize - 1;

        private Entry[][] _chunks = [];

        internal int Count { get; private set; }

        internal Entry this[int index]
        {
            get
            {
                ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual((uint)index, (uint)Count, nameof(index));
                return _chunks[index >> ChunkBits][index & ChunkMask];
            }
            set
            {
                ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual((uint)index, (uint)Count, nameof(index));
                _chunks[index >> ChunkBits][index & ChunkMask] = value;
            }
        }

        internal void Add(Entry entry)
        {
            var chunk = Count >> ChunkBits;
            var slot = Count & ChunkMask;
            if (chunk == _chunks.Length || _chunks[chunk] is null || slot == _chunks[chunk].Length)
                Grow(chunk, slot);

            _chunks[chunk][slot] = entry;
            Count++;
        }

        internal void Clear()
        {
            _chunks = [];
            Count = 0;
        }

        private void Grow(int chunk, int slot)
        {
            if (chunk == _chunks.Length)
                Array.Resize(ref _chunks, Math.Max(1, chunk * 2));

            var length = chunk == 0 ? Math.Clamp(slot * 2, 4, ChunkSize) : ChunkSize;
            Array.Resize(ref _chunks[chunk], length);
        }
    }

    [DebuggerDisplay("{Text.Value}:{RefCount} (Shared:{!Text.Inline})")]
    private readonly struct Entry
    {
        internal readonly Text Text;

        /// <summary>
        /// How many objects (cells, pivot cache entries...) reference the text.
        /// </summary>
        internal readonly int RefCount;

        /// <summary>
        /// The index of the text in the shared string table of the file it was loaded from, or
        /// <see cref="NoFileIndex"/> for a text that was not loaded from one.
        /// </summary>
        internal readonly int FileIndex;

        internal const int NoFileIndex = -1;

        internal Entry(Text text, int refCount, int fileIndex = NoFileIndex)
        {
            Text = text;
            RefCount = refCount;
            FileIndex = fileIndex;
        }
    }
}
