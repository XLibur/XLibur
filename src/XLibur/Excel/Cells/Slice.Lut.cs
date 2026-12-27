using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Diagnostics.CodeAnalysis;
using System.Numerics;
using System.Runtime.InteropServices;
using XLibur.Extensions;

namespace XLibur.Excel;

internal sealed partial class Slice<TElement>
{
    /// <summary>
    /// <para>
    /// Memory efficient look up table. The table is 2-level structure,
    /// where elements of the the top level are potentially nullable
    /// references to buckets of up-to 32 items in bottom level.
    /// </para>
    /// <para>
    /// Both level can increase size through doubling, through
    /// only the top one can be indefinite size.
    /// </para>
    /// </summary>
    private sealed class Lut<T>
    {
        private const int BottomLutBits = 5;
        private const int BottomLutMask = (1 << BottomLutBits) - 1;
        private const int BucketWidth = 1 << BottomLutBits;

        /// <summary>
        /// The default value lut ref returns for elements not defined in the lut.
        /// </summary>
        private static readonly T DefaultValue = default!;

        /// <summary>
        /// A sparse array of values in the lut. The top level always allocated at least one element.
        /// </summary>
        private LutBucket[] _buckets = new LutBucket[1];

        private readonly bool _startBucketFullAfterFullBucket;

        /// <param name="startBucketFullAfterFullBucket">
        /// Give a new bucket all 32 slots when the bucket before it is full. Right for the rows
        /// of a sheet, which run on for thousands. Wrong for the columns of a row, which mostly
        /// end a few columns past a full bucket.
        /// </param>
        internal Lut(bool startBucketFullAfterFullBucket = false)
        {
            _startBucketFullAfterFullBucket = startBucketFullAfterFullBucket;
        }

        /// <summary>
        /// Get maximal node that is used. Return -1 if LUT is unused.
        /// </summary>
        internal int MaxUsedIndex { get; private set; } = -1;

        /// <summary>
        /// Does LUT contains at least one used element?
        /// </summary>
        internal bool IsEmpty => MaxUsedIndex < 0;

        /// <summary>
        /// Get a value at specified index.
        /// </summary>
        /// <param name="index">Index, starting at 0.</param>
        /// <returns>Reference to an element at index, if the element is used, otherwise <see cref="DefaultValue"/>.</returns>
        internal ref readonly T Get(int index)
        {
            var (topIdx, bottomIdx) = SplitIndex(index);
            if (topIdx >= _buckets.Length)
                return ref DefaultValue;

            if (!IsUsed(topIdx, bottomIdx))
                return ref DefaultValue;

            var nodes = _buckets[topIdx].Nodes!;
            return ref nodes[bottomIdx];
        }

        /// <summary>
        /// The element at an index that <see cref="IsUsed(int)"/>, to change in place. The caller must
        /// leave it other than <c>default</c>, because the used flag is not updated.
        /// </summary>
        internal ref T GetUsedForUpdate(int index)
        {
            Debug.Assert(IsUsed(index));
            return ref _buckets[index >> BottomLutBits].Nodes![index & BottomLutMask];
        }

        /// <summary>
        /// Does the index set a mask of used index (=was value set and not cleared)?
        /// </summary>
        internal bool IsUsed(int index)
        {
            var (topIdx, bottomIdx) = SplitIndex(index);
            if (topIdx >= _buckets.Length)
                return false;

            return IsUsed(topIdx, bottomIdx);
        }

        /// <summary>
        /// Set/clar an element at index to a specified value.
        /// The used flag will be if the value is <c>default</c> or not.
        /// </summary>
        internal void Set(int index, T value)
        {
            var (topIdx, bottomIdx) = SplitIndex(index);

            SetValue(value, topIdx, bottomIdx);

            var valueIsDefault = EqualityComparer<T>.Default.Equals(value, DefaultValue);
            if (valueIsDefault)
                ClearBitmap(topIdx, bottomIdx);
            else
                SetBitmap(topIdx, bottomIdx);

            if (_buckets[topIdx].Bitmap == 0)
                _buckets[topIdx] = new LutBucket(null, 0);

            RecalculateMaxIndex(index, valueIsDefault);
        }

        /// <summary>
        /// Fast path for setting a value that the caller guarantees is not <c>default</c>.
        /// Skips the <see cref="EqualityComparer{T}"/> check and always sets the bitmap bit.
        /// </summary>
        internal void SetNonDefault(int index, T value)
        {
            var (topIdx, bottomIdx) = SplitIndex(index);
            SetValue(value, topIdx, bottomIdx);
            SetBitmap(topIdx, bottomIdx);

            if (index > MaxUsedIndex)
                MaxUsedIndex = index;
        }

        /// <summary>
        /// Moves every element at <paramref name="firstIndex"/> or later <paramref name="distance"/>
        /// indexes up, and leaves the indexes they came from unused.
        /// </summary>
        /// <remarks>
        /// Each step moves the longest run that lies in one bucket at both ends, from the last run to the
        /// first, so an element is never written over one that has not moved yet.
        /// </remarks>
        internal void ShiftUpFrom(int firstIndex, int distance)
        {
            var end = MaxUsedIndex + 1;
            if (firstIndex >= end)
                return;

            var newMaxUsedIndex = MaxUsedIndex + distance;
            while (end > firstIndex)
            {
                var length = Math.Min(LengthInBucketBefore(end), LengthInBucketBefore(end + distance));
                length = Math.Min(length, end - firstIndex);
                end -= length;
                MoveRun(end, end + distance, length);
            }

            for (var index = firstIndex; index < firstIndex + distance;)
            {
                var length = Math.Min(BucketWidth - (index & BottomLutMask), firstIndex + distance - index);
                ClearRun(index, length);
                index += length;
            }

            MaxUsedIndex = newMaxUsedIndex;
        }

        /// <summary>How many indexes before <paramref name="end"/> are in the bucket of the last of them.</summary>
        private static int LengthInBucketBefore(int end) => ((end - 1) & BottomLutMask) + 1;

        /// <summary>Moves a run that lies in one bucket at both ends. What was in its target is lost.</summary>
        private void MoveRun(int source, int target, int length)
        {
            var (sourceTop, sourceBottom) = SplitIndex(source);
            var used = (_buckets[sourceTop].Bitmap >> sourceBottom) & RunMask(length);
            if (used == 0)
            {
                ClearRun(target, length);
                return;
            }

            var (targetTop, targetBottom) = SplitIndex(target);
            var copied = used.GetHighestSetBit() + 1;
            if (targetTop >= _buckets.Length)
                Array.Resize(ref _buckets, DoubleToFit(_buckets.Length, targetTop));

            var targetNodes = EnsureBottomNodes(targetTop, targetBottom + copied - 1);
            Array.Copy(_buckets[sourceTop].Nodes!, sourceBottom, targetNodes, targetBottom, copied);
            ClearRun(target + copied, length - copied);
            var kept = _buckets[targetTop].Bitmap & ~(RunMask(length) << targetBottom);
            _buckets[targetTop] = new LutBucket(targetNodes, kept | used << targetBottom);
        }

        /// <summary>Clears a run that lies in one bucket.</summary>
        private void ClearRun(int index, int length)
        {
            var (topIdx, bottomIdx) = SplitIndex(index);
            if (length == 0 || topIdx >= _buckets.Length || _buckets[topIdx].Nodes is not { } nodes)
                return;

            var bitmap = _buckets[topIdx].Bitmap & ~(RunMask(length) << bottomIdx);
            if (bottomIdx < nodes.Length)
                Array.Clear(nodes, bottomIdx, Math.Min(length, nodes.Length - bottomIdx));
            _buckets[topIdx] = bitmap == 0 ? default : new LutBucket(nodes, bitmap);
        }

        private static uint RunMask(int length) => uint.MaxValue >> (BucketWidth - length);

        private void SetValue(T value, int topIdx, int bottomIdx)
        {
            if (topIdx >= _buckets.Length)
                Array.Resize(ref _buckets, DoubleToFit(_buckets.Length, topIdx));

            var nodes = EnsureBottomNodes(topIdx, bottomIdx);
            nodes[bottomIdx] = value;
        }

        /// <summary>
        /// Get the nodes of the bottom bucket at <paramref name="topIdx"/>, creating or enlarging
        /// them so that <paramref name="bottomIdx"/> is in range.
        /// </summary>
        private T[] EnsureBottomNodes(int topIdx, int bottomIdx)
        {
            var bucket = _buckets[topIdx];
            if (bucket.Nodes is null)
            {
                var newNodes = new T[NewBucketLength(topIdx, bottomIdx)];
                _buckets[topIdx] = new LutBucket(newNodes, 0);
                return newNodes;
            }

            // Bottom exists, but might not be large enough
            var bucketNodes = bucket.Nodes;
            if (bottomIdx < bucketNodes.Length)
                return bucketNodes;

            Array.Resize(ref bucketNodes, DoubleToFit(bucketNodes.Length, bottomIdx));
            _buckets[topIdx] = new LutBucket(bucketNodes, bucket.Bitmap);
            return bucketNodes;
        }

        private int NewBucketLength(int topIdx, int bottomIdx)
            => PreviousBucketIsFull(topIdx) ? BucketWidth : DoubleToFit(4, bottomIdx);

        private bool PreviousBucketIsFull(int topIdx)
            => _startBucketFullAfterFullBucket && topIdx > 0 && _buckets[topIdx - 1].Bitmap == uint.MaxValue;

        private static (int TopLevelIndex, int BottomLevelIndex) SplitIndex(int index)
        {
            var topIdx = index >> BottomLutBits;
            var bottomIdx = index & BottomLutMask;
            return (topIdx, bottomIdx);
        }

        private bool IsUsed(int topIdx, int bottomIdx)
            => (_buckets[topIdx].Bitmap & (1 << bottomIdx)) != 0;

        private void SetBitmap(int topIdx, int bottomIdx)
            => _buckets[topIdx] = new LutBucket(_buckets[topIdx].Nodes, _buckets[topIdx].Bitmap | (uint)1 << bottomIdx);

        private void ClearBitmap(int topIdx, int bottomIdx)
            => _buckets[topIdx] = new LutBucket(_buckets[topIdx].Nodes, _buckets[topIdx].Bitmap & ~((uint)1 << bottomIdx));

        private void RecalculateMaxIndex(int index, bool valueIsDefault)
        {
            if (!valueIsDefault)
            {
                // Setting a non-default value — max can only increase or stay the same.
                if (index > MaxUsedIndex)
                    MaxUsedIndex = index;
            }
            else
            {
                // Clearing a value — max may need to decrease if we cleared the current max.
                if (index >= MaxUsedIndex)
                    MaxUsedIndex = CalculateMaxIndex();
            }
        }

        private int CalculateMaxIndex()
        {
            for (var bucketIdx = _buckets.Length - 1; bucketIdx >= 0; --bucketIdx)
            {
                var bitmap = _buckets[bucketIdx].Bitmap;
                if (bitmap != 0)
                {
                    return (bucketIdx << BottomLutBits) + bitmap.GetHighestSetBit();
                }
            }

            return -1;
        }

        /// <summary>
        /// A bucket of bottom layer of LUT. Each bucket has up-to 32 elements.
        /// </summary>
        [StructLayout(LayoutKind.Sequential, Pack = 4)]
        private readonly struct LutBucket
        {
            public readonly T[]? Nodes;

            /// <summary>
            /// <para>
            /// A bitmap array that indicates which nodes have a set/no-default values values
            /// (1 = value has been set and there is an element in the <see cref="_buckets"/>,
            /// 0 = value hasn't been set and <see cref="_buckets"/> might exist or not).
            /// If the element at some index is not is not set and lut is asked for a value,
            /// it should return <see cref="DefaultValue"/>.
            /// </para>
            /// <para>
            /// The length of the bitmap array is same as the <see cref="_buckets"/>, for each
            /// bottom level bucket, the element of index 0 in the bucket is represented by
            /// lowest bit, element 31 is represented by highest bit.
            /// </para>
            /// <para>
            /// This is useful to make a distinction between a node that is empty
            /// and a node that had it's value se to <see cref="DefaultValue"/>.
            /// </para>
            /// </summary>
            public readonly uint Bitmap;

            internal LutBucket(T[]? nodes, uint bitmap)
            {
                Nodes = nodes;
                Bitmap = bitmap;
            }
        }

        /// <summary>
        /// Enumerator of LUT used values from low index to high.
        /// </summary>
        internal struct LutEnumerator
        {
            private readonly Lut<T> _lut;
            private readonly int _endIdx;
            private int _idx;

            /// <summary>
            /// Create a new enumerator from subset of elements.
            /// </summary>
            /// <param name="lut">Lookup table to traverse.</param>
            /// <param name="startIdx">First desired index, included.</param>
            /// <param name="endIdx">Last desired index, included.</param>
            internal LutEnumerator(Lut<T> lut, int startIdx, int endIdx)
            {
                Debug.Assert(startIdx <= endIdx);
                _lut = lut;
                _idx = startIdx - 1;
                _endIdx = endIdx;
            }

            public ref T Current => ref _lut._buckets[_idx >> BottomLutBits].Nodes![_idx & BottomLutMask];

            /// <summary>
            /// Index of current element in the LUT. Only valid, if enumerator is valid.
            /// </summary>
            public int Index => _idx;

            public bool MoveNext()
            {
                var usedIndex = GetNextUsedIndexAtOrLater(_idx + 1);
                if (usedIndex > _endIdx)
                    return false;

                _idx = usedIndex;
                return true;
            }

            private int GetNextUsedIndexAtOrLater(int index)
            {
                var buckets = _lut._buckets;
                var (topIdx, bottomIdx) = SplitIndex(index);

                while (topIdx < buckets.Length)
                {
                    var setBitIndex = buckets[topIdx].Bitmap.GetLowestSetBitAbove(bottomIdx);
                    if (setBitIndex >= 0)
                        return topIdx * 32 + setBitIndex;

                    ++topIdx;
                    bottomIdx = 0;
                }

                // We are the end of LUT
                return int.MaxValue;
            }
        }

        /// <summary>
        /// Enumerator of LUT used values from high index to low index.
        /// </summary>
        internal struct ReverseLutEnumerator
        {
            private readonly Lut<T> _lut;
            private readonly int _startIdx;
            private int _idx;

            internal ReverseLutEnumerator(Lut<T> lut, int startIdx, int endIdx)
            {
                Debug.Assert(startIdx <= endIdx);
                _lut = lut;
                _idx = endIdx + 1;
                _startIdx = startIdx;
            }

            public ref T Current => ref _lut._buckets[_idx >> BottomLutBits].Nodes![_idx & BottomLutMask];

            public int Index => _idx;

            public bool MoveNext()
            {
                var usedIndex = GetPrevIndexAtOrBefore(_idx - 1);
                if (usedIndex < _startIdx)
                    return false;

                _idx = usedIndex;
                return true;
            }

            private int GetPrevIndexAtOrBefore(int index)
            {
                var buckets = _lut._buckets;
                var (topIdx, bottomIdx) = SplitIndex(index);
                if (topIdx >= buckets.Length)
                {
                    topIdx = buckets.Length - 1;
                    bottomIdx = 31;
                }

                while (topIdx >= 0)
                {
                    var setBitIndex = buckets[topIdx].Bitmap.GetHighestSetBitBelow(bottomIdx);
                    if (setBitIndex >= 0)
                        return topIdx * 32 + setBitIndex;

                    --topIdx;
                    bottomIdx = 31;
                }

                return int.MinValue;
            }
        }
    }

    /// <summary>
    /// Double <paramref name="size"/> until <paramref name="index"/> fits in an array of that size.
    /// </summary>
    private static int DoubleToFit(int size, int index)
    {
        while (index >= size)
            size *= 2;

        return size;
    }

    /// <summary>
    /// Compact per-row storage. For narrow rows (all columns &lt; 32), stores a flat
    /// array indexed by column with a 32-bit bitmap. For wide rows, delegates to
    /// a full <see cref="Lut{T}"/>. Default struct represents an empty row, allowing
    /// storage in the outer <see cref="Lut{T}"/> without per-row heap allocations.
    /// </summary>
    private struct RowData : IEquatable<RowData>
    {
        private static readonly TElement ElementDefault = default!;

        /// <summary>
        /// Discriminated storage: null (empty), TElement[] (narrow), Lut&lt;TElement&gt; (wide), or,
        /// when <see cref="_isSingle"/>, the row's only element.
        /// </summary>
        private object? _storage;

        /// <summary>
        /// In narrow mode, bit i set means column i is used. Unused in wide mode.
        /// </summary>
        private uint _bitmap;

        /// <summary>
        /// The row holds one element, of a reference type, in <see cref="_storage"/> itself. It costs
        /// no array. In a 64-bit process the flag sits in what would be padding.
        /// </summary>
        private bool _isSingle;

        internal readonly bool IsEmpty => _storage is null;

        internal readonly bool IsNonEmpty => _storage is not null;

        internal readonly int MaxUsedIndex
        {
            get
            {
                if (_storage is Lut<TElement> lut)
                    return lut.MaxUsedIndex;

                return _bitmap == 0 ? -1 : _bitmap.GetHighestSetBit();
            }
        }

        /// <remarks>
        /// A single element is read once and its type checked. A thread that wrongly reads while
        /// another writes can see the flag of one state and the storage of the other, and then gets
        /// the default, never an array taken for an element.
        /// </remarks>
        internal readonly TElement Get(int columnIndex)
        {
            if (_isSingle)
                return IsUsed(columnIndex) && _storage is TElement single ? single : ElementDefault;

            return GetRef(columnIndex);
        }

        /// <summary>
        /// <see cref="Get"/> without the copy, for a row that is not <see cref="_isSingle"/>.
        /// </summary>
        internal readonly ref readonly TElement GetRef(int columnIndex)
        {
            if (_storage is TElement[] nodes)
            {
                if (columnIndex >= nodes.Length || (_bitmap & (1u << columnIndex)) == 0)
                    return ref ElementDefault;

                return ref nodes[columnIndex];
            }

            if (_storage is Lut<TElement> lut)
                return ref lut.Get(columnIndex);

            return ref ElementDefault;
        }

        internal readonly bool IsUsed(int columnIndex)
        {
            if (_storage is Lut<TElement> lut)
                return lut.IsUsed(columnIndex);

            return columnIndex < 32 && (_bitmap & (1u << columnIndex)) != 0;
        }

        internal void Set(int columnIndex, TElement value)
        {
            if (_isSingle)
            {
                if (EqualityComparer<TElement>.Default.Equals(value, ElementDefault))
                {
                    if (IsUsed(columnIndex))
                        this = default;
                    return;
                }

                SetNonDefaultInSingle(columnIndex, value);
                return;
            }

            if (_storage is Lut<TElement> lut)
            {
                lut.Set(columnIndex, value);
                if (lut.IsEmpty)
                    _storage = null;
                return;
            }

            if (columnIndex >= 32)
            {
                UpgradeToWideAndSet(columnIndex, value);
                return;
            }

            // Narrow mode
            var nodes = EnsureNarrowNodes(columnIndex);
            nodes[columnIndex] = value;

            var valueIsDefault = EqualityComparer<TElement>.Default.Equals(value, ElementDefault);
            if (valueIsDefault)
                _bitmap &= ~(1u << columnIndex);
            else
                _bitmap |= 1u << columnIndex;

            if (_bitmap == 0)
                _storage = null;
        }

        /// <summary>
        /// Fast path for setting a value that the caller guarantees is not <c>default</c>.
        /// Skips the <see cref="EqualityComparer{TElement}"/> check and always sets the bitmap bit.
        /// </summary>
        internal void SetNonDefault(int columnIndex, TElement value)
        {
            if (_isSingle)
            {
                SetNonDefaultInSingle(columnIndex, value);
                return;
            }

            if (_storage is Lut<TElement> lut)
            {
                lut.SetNonDefault(columnIndex, value);
                return;
            }

            if (columnIndex >= 32)
            {
                UpgradeToWideAndSet(columnIndex, value);
                return;
            }

            // Narrow mode
            var nodes = EnsureNarrowNodes(columnIndex);
            nodes[columnIndex] = value;
            _bitmap |= 1u << columnIndex;
        }

        /// <summary>
        /// Replaces the only element, or moves it to an array to make room for a second one.
        /// </summary>
        private void SetNonDefaultInSingle(int columnIndex, TElement value)
        {
            if (IsUsed(columnIndex))
            {
                _storage = value;
                return;
            }

            var existingIndex = BitOperations.TrailingZeroCount(_bitmap);
            // A second element past the bitmap makes the row wide, so the array only carries the first.
            var lastNarrowIndex = columnIndex < 32 ? Math.Max(existingIndex, columnIndex) : existingIndex;
            var nodes = new TElement[DoubleToFit(4, lastNarrowIndex)];
            nodes[existingIndex] = (TElement)_storage!;
            _storage = nodes;
            _isSingle = false;
            SetNonDefault(columnIndex, value);
        }

        /// <summary>
        /// Get the flat array of a narrow row, creating or enlarging it so that
        /// <paramref name="columnIndex"/> is in range.
        /// </summary>
        private TElement[] EnsureNarrowNodes(int columnIndex)
        {
            if (_storage is not TElement[] nodes)
            {
                nodes = new TElement[DoubleToFit(4, columnIndex)];
                _storage = nodes;
            }
            else if (columnIndex >= nodes.Length)
            {
                Array.Resize(ref nodes, DoubleToFit(nodes.Length, columnIndex));
                _storage = nodes;
            }

            return nodes;
        }

        /// <summary>The first used column of a narrow row.</summary>
        internal readonly int FirstNarrowIndex => BitOperations.TrailingZeroCount(_bitmap);

        /// <summary>Does the row hold an array that a value at the column makes longer, without making the row wide?</summary>
        internal readonly bool IsNarrowArrayTooShortFor(int columnIndex)
            => columnIndex < 32 && _storage is TElement[] nodes && columnIndex >= nodes.Length;

        /// <summary>Lengthens the array of a narrow row, unless it already has that length.</summary>
        internal void LengthenNarrowArray(int length)
        {
            var nodes = (TElement[])_storage!;
            if (length <= nodes.Length)
                return;

            Array.Resize(ref nodes, length);
            _storage = nodes;
        }

        /// <summary>
        /// Moves every element at <paramref name="firstIndex"/> or later <paramref name="distance"/>
        /// columns right. The row stays used.
        /// </summary>
        internal void ShiftRight(int firstIndex, int distance)
        {
            if (_storage is Lut<TElement> lut && !_isSingle)
            {
                lut.ShiftUpFrom(firstIndex, distance);
                return;
            }

            var moved = _bitmap & NarrowColumnMask(firstIndex, 31);
            if (moved == 0)
                return;

            var lastIndex = moved.GetHighestSetBit();
            if (lastIndex + distance >= 32)
            {
                ShiftRightToWide(firstIndex, distance);
                return;
            }

            if (!_isSingle)
            {
                var nodes = EnsureNarrowNodes(lastIndex + distance);
                Array.Copy(nodes, firstIndex, nodes, firstIndex + distance, lastIndex - firstIndex + 1);
                Array.Clear(nodes, firstIndex, distance);
            }

            _bitmap = _bitmap & ~moved | moved << distance;
        }

        private void ShiftRightToWide(int firstIndex, int distance)
        {
            var lut = new Lut<TElement>();
            for (var remaining = _bitmap; remaining != 0; remaining &= remaining - 1)
            {
                var index = BitOperations.TrailingZeroCount(remaining);
                lut.SetNonDefault(index < firstIndex ? index : index + distance, Get(index));
            }

            this = new RowData { _storage = lut };
        }

        private void UpgradeToWideAndSet(int columnIndex, TElement value)
        {
            var lut = new Lut<TElement>();
            if (_storage is TElement[] existingNodes)
            {
                var bm = _bitmap;
                while (bm != 0)
                {
                    var bit = BitOperations.TrailingZeroCount(bm);
                    lut.Set(bit, existingNodes[bit]);
                    bm &= bm - 1;
                }
            }

            lut.Set(columnIndex, value);
            _storage = lut;
            _bitmap = 0;
        }

        /// <summary>
        /// The array length to give a new row below this one whose first value is at
        /// <paramref name="columnIndex"/>: this row's length, when this row is narrow and more than
        /// half full and the new row starts at or before it. Otherwise 0.
        /// </summary>
        internal readonly int NarrowLengthForRowBelow(int columnIndex)
        {
            if (_storage is not TElement[] || columnIndex > BitOperations.TrailingZeroCount(_bitmap))
                return 0;

            var needed = DoubleToFit(4, _bitmap.GetHighestSetBit());
            return BitOperations.PopCount(_bitmap) * 2 > needed ? needed : 0;
        }

        /// <param name="columnIndex">Zero-based column of the first value.</param>
        /// <param name="value">The first value.</param>
        /// <param name="narrowLength">
        /// The array length to start a narrow row with, or 0 to fit <paramref name="columnIndex"/> only.
        /// </param>
        internal static RowData CreateForSet(int columnIndex, TElement value, int narrowLength)
        {
            if (columnIndex >= 32)
            {
                var lut = new Lut<TElement>();
                lut.Set(columnIndex, value);
                return new RowData { _storage = lut };
            }

            // A dense row above hints that this row gets more elements, so it starts with their array.
            if (!typeof(TElement).IsValueType && narrowLength == 0)
                return new RowData { _storage = value, _bitmap = 1u << columnIndex, _isSingle = true };

            var nodes = new TElement[Math.Max(DoubleToFit(4, columnIndex), narrowLength)];
            nodes[columnIndex] = value;
            return new RowData { _storage = nodes, _bitmap = 1u << columnIndex };
        }

        internal readonly ColumnEnumerator GetColumnEnumerator(int startCol, int endCol)
        {
            if (_isSingle)
                return new ColumnEnumerator(Get(BitOperations.TrailingZeroCount(_bitmap)), _bitmap, startCol, endCol);

            if (_storage is TElement[] nodes)
                return new ColumnEnumerator(nodes, _bitmap, startCol, endCol);

            if (_storage is Lut<TElement> lut)
                return new ColumnEnumerator(lut, startCol, endCol);

            return default;
        }

        internal readonly ReverseColumnEnumerator GetReverseColumnEnumerator(int startCol, int endCol)
        {
            if (_isSingle)
                return new ReverseColumnEnumerator(Get(BitOperations.TrailingZeroCount(_bitmap)), _bitmap, startCol, endCol);

            if (_storage is TElement[] nodes)
                return new ReverseColumnEnumerator(nodes, _bitmap, startCol, endCol);

            if (_storage is Lut<TElement> lut)
                return new ReverseColumnEnumerator(lut, startCol, endCol);

            return default;
        }

        public readonly bool Equals(RowData other)
            => ReferenceEquals(_storage, other._storage) && _bitmap == other._bitmap;

        public readonly override bool Equals(object? obj)
            => obj is RowData other && Equals(other);

        public readonly override int GetHashCode()
            => HashCode.Combine(_storage, _bitmap);
    }

    /// <summary>
    /// The bits of a narrow row's bitmap that fall in [<paramref name="startCol"/>, <paramref name="endCol"/>].
    /// </summary>
    /// <remarks>
    /// C# takes a 32-bit shift count modulo 32, so <c>1u &lt;&lt; startCol</c> for a start past the
    /// bitmap wraps round: a range starting at XFB (index 16,381) kept bits 29 to 31, and its used
    /// cells included AD to AF (#773). A narrow row has nothing at or past index 32, so such a range
    /// selects nothing.
    /// </remarks>
    private static uint NarrowColumnMask(int startCol, int endCol)
    {
        if (startCol > 31)
            return 0;

        var mask = endCol < 31 ? (1u << (endCol + 1)) - 1 : ~0u;
        if (startCol > 0)
            mask &= ~((1u << startCol) - 1);

        return mask;
    }

    /// <summary>
    /// Forward column enumerator that works with both narrow (flat array) and wide (Lut) row storage.
    /// </summary>
    private struct ColumnEnumerator
    {
        private readonly TElement[]? _nodes;
        private readonly TElement _single;
        private uint _remainingBits;
        private Lut<TElement>.LutEnumerator _lutEnumerator;
        private int _idx;
        private readonly bool _isWide;

        internal ColumnEnumerator(TElement single, uint bitmap, int startCol, int endCol)
        {
            _single = single;
            _nodes = null;
            _isWide = false;
            _idx = -1;
            _lutEnumerator = default;
            _remainingBits = bitmap & NarrowColumnMask(startCol, endCol);
        }

        internal ColumnEnumerator(TElement[] nodes, uint bitmap, int startCol, int endCol)
        {
            _single = default!;
            _nodes = nodes;
            _isWide = false;
            _idx = -1;
            _lutEnumerator = default;
            _remainingBits = bitmap & NarrowColumnMask(startCol, endCol);
        }

        internal ColumnEnumerator(Lut<TElement> lut, int startCol, int endCol)
        {
            _single = default!;
            _isWide = true;
            _nodes = null;
            _remainingBits = 0;
            _idx = -1;
            _lutEnumerator = new Lut<TElement>.LutEnumerator(lut, startCol, endCol);
        }

        [UnscopedRef]
        public ref readonly TElement Current
        {
            get
            {
                if (_isWide)
                    return ref _lutEnumerator.Current;

                if (_nodes is null)
                    return ref _single;

                return ref _nodes[_idx];
            }
        }

        public int Index
        {
            get
            {
                if (_isWide)
                    return _lutEnumerator.Index;

                return _idx;
            }
        }

        public bool MoveNext()
        {
            if (_isWide)
                return _lutEnumerator.MoveNext();

            if (_remainingBits == 0)
                return false;

            _idx = BitOperations.TrailingZeroCount(_remainingBits);
            _remainingBits &= _remainingBits - 1;
            return true;
        }
    }

    /// <summary>
    /// Reverse column enumerator that works with both narrow (flat array) and wide (Lut) row storage.
    /// </summary>
    private struct ReverseColumnEnumerator
    {
        private readonly TElement[]? _nodes;
        private readonly TElement _single;
        private uint _remainingBits;
        private Lut<TElement>.ReverseLutEnumerator _lutEnumerator;
        private int _idx;
        private readonly bool _isWide;

        internal ReverseColumnEnumerator(TElement single, uint bitmap, int startCol, int endCol)
        {
            _single = single;
            _nodes = null;
            _isWide = false;
            _idx = -1;
            _lutEnumerator = default;
            _remainingBits = bitmap & NarrowColumnMask(startCol, endCol);
        }

        internal ReverseColumnEnumerator(TElement[] nodes, uint bitmap, int startCol, int endCol)
        {
            _single = default!;
            _nodes = nodes;
            _isWide = false;
            _idx = -1;
            _lutEnumerator = default;
            _remainingBits = bitmap & NarrowColumnMask(startCol, endCol);
        }

        internal ReverseColumnEnumerator(Lut<TElement> lut, int startCol, int endCol)
        {
            _single = default!;
            _isWide = true;
            _nodes = null;
            _remainingBits = 0;
            _idx = -1;
            _lutEnumerator = new Lut<TElement>.ReverseLutEnumerator(lut, startCol, endCol);
        }

        [UnscopedRef]
        public ref readonly TElement Current
        {
            get
            {
                if (_isWide)
                    return ref _lutEnumerator.Current;

                if (_nodes is null)
                    return ref _single;

                return ref _nodes[_idx];
            }
        }

        public int Index
        {
            get
            {
                if (_isWide)
                    return _lutEnumerator.Index;

                return _idx;
            }
        }

        public bool MoveNext()
        {
            if (_isWide)
                return _lutEnumerator.MoveNext();

            if (_remainingBits == 0)
                return false;

            _idx = 31 - BitOperations.LeadingZeroCount(_remainingBits);
            _remainingBits &= ~(1u << _idx);
            return true;
        }
    }
}
