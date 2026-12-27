using System.Collections.Generic;

namespace XLibur.Excel.IO.Binary;

/// <summary>
/// The metadata of cells: which hold a dynamic array, and which have a rich value, such as a picture or
/// an error of a newer kind. Any other metadata, such as that of a cube function, is not converted.
/// </summary>
internal sealed class BinaryMetadata
{
    private const string DynamicArrayType = "XLDAPR";
    private const string RichValueType = "XLRICHVALUE";
    private const string DynamicArrayNamespace = "http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray";
    private const string DynamicArrayExtension = "{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}";
    private const string RichValueNamespace = "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata";
    private const string RichValueExtension = "{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}";

    private static readonly string[] Behaviours =
    [
        "copy", "pasteAll", "pasteValues", "merge", "splitFirst", "rowColShift", "clearFormats", "clearComments",
        "assign", "coerce",
    ];

    private readonly List<FutureType> _types = [];
    private readonly BlockList _cellBlocks = new();
    private readonly BlockList _valueBlocks = new();

    internal bool IsEmpty => _cellBlocks.Items.Count == 0 && _valueBlocks.Items.Count == 0;

    /// <summary>The number to write for a cell that names its cell metadata by <paramref name="index"/>, or null.</summary>
    internal int? CellIndexOf(uint index) => _cellBlocks.IndexOf(index);

    /// <summary>The number to write for a cell that names its value metadata by <paramref name="index"/>, or null.</summary>
    internal int? ValueIndexOf(uint index) => _valueBlocks.IndexOf(index);

    internal static BinaryMetadata Read(BinaryRecordReader reader)
    {
        var metadata = new BinaryMetadata();
        uint typeCount = 0;
        FutureType? store = null;
        var blocks = metadata._valueBlocks;
        while (reader.Read())
        {
            var record = reader.Record;
            switch (reader.Type)
            {
                case BinaryRecordType.Mdtinfo:
                    typeCount++;
                    _ = record.Bytes(8);
                    var name = record.Text();
                    if (name is DynamicArrayType or RichValueType)
                        metadata._types.Add(new FutureType(name, typeCount));
                    break;
                case BinaryRecordType.BeginEsfmd:
                    _ = record.UInt32();
                    var storeName = record.Text();
                    store = metadata._types.Find(type => type.Name == storeName);
                    break;
                case BinaryRecordType.EndDynamicArrayPr:
                    store?.Values.Add(record.UInt16());
                    break;
                case BinaryRecordType.EndRichValueBlock:
                    _ = record.UInt32();
                    store?.Values.Add(record.UInt32());
                    break;
                case BinaryRecordType.BeginEsmdb:
                    _ = record.UInt32();
                    blocks = record.Boolean32() ? metadata._cellBlocks : metadata._valueBlocks;
                    break;
                case BinaryRecordType.Mdb:
                    blocks.Add(metadata.ReadBlock(ref record));
                    break;
            }
        }

        return metadata;
    }

    /// <summary>The first metadata of a block that is kept, as the place of its type and the value, or null.</summary>
    private (int Type, uint Value)? ReadBlock(ref BinaryRecord record)
    {
        const int itemLength = 8;
        var count = record.Count(itemLength);
        for (var i = 0; i < count; i++)
        {
            var number = record.UInt32();
            var value = record.UInt32();
            var type = _types.FindIndex(kept => kept.Number == number);
            if (type >= 0 && value < _types[type].Values.Count)
                return (type, value);
        }

        return null;
    }

    internal void Write(BinaryXmlWriter xml)
    {
        xml.StartRoot("metadata");
        xml.Start("metadataTypes");
        xml.Attribute("count", _types.Count);
        foreach (var type in _types)
        {
            xml.Start("metadataType");
            xml.Attribute("name", type.Name);
            xml.Attribute("minSupportedVersion", 120000);
            foreach (var behaviour in Behaviours)
                xml.Attribute(behaviour, 1);

            xml.Flag("cellMeta", type.Name == DynamicArrayType);
            xml.End();
        }

        xml.End();

        foreach (var type in _types)
            WriteValues(xml, type);

        WriteBlocks(xml, "cellMetadata", _cellBlocks);
        WriteBlocks(xml, "valueMetadata", _valueBlocks);
        xml.EndDocument();
    }

    private static void WriteValues(BinaryXmlWriter xml, FutureType type)
    {
        if (type.Values.Count == 0)
            return;

        xml.Start("futureMetadata");
        xml.Attribute("name", type.Name);
        xml.Attribute("count", type.Values.Count);
        foreach (var value in type.Values)
        {
            xml.Start("bk");
            xml.Start("extLst");
            xml.Start("ext");
            if (type.Name == DynamicArrayType)
            {
                xml.Attribute("uri", DynamicArrayExtension);
                xml.Start("xda", "dynamicArrayProperties", DynamicArrayNamespace);
                xml.Attribute("fDynamic", value & 1);
                xml.Attribute("fCollapsed", (value >> 1) & 1);
            }
            else
            {
                xml.Attribute("uri", RichValueExtension);
                xml.Start("xlrd", "rvb", RichValueNamespace);
                xml.Attribute("i", value);
            }

            xml.End();
            xml.End();
            xml.End();
            xml.End();
        }

        xml.End();
    }

    private static void WriteBlocks(BinaryXmlWriter xml, string element, BlockList blocks)
    {
        if (blocks.Items.Count == 0)
            return;

        xml.Start(element);
        xml.Attribute("count", blocks.Items.Count);
        foreach (var (type, value) in blocks.Items)
        {
            xml.Start("bk");
            xml.Start("rc");
            xml.Attribute("t", type + 1);
            xml.Attribute("v", value);
            xml.End();
            xml.End();
        }

        xml.End();
    }

    /// <summary>A type of metadata that is kept.</summary>
    /// <param name="Name">Its name.</param>
    /// <param name="Number">The number the binary part names it by, from 1.</param>
    private sealed record FutureType(string Name, uint Number)
    {
        /// <summary>The flags of a dynamic array, or the index of a rich value.</summary>
        internal List<uint> Values { get; } = [];
    }

    /// <summary>The blocks that are kept, by the number a cell of the binary part names each by, from 1.</summary>
    private sealed class BlockList
    {
        private readonly Dictionary<uint, int> _indexes = [];
        private uint _read;

        internal List<(int Type, uint Value)> Items { get; } = [];

        internal void Add((int Type, uint Value)? block)
        {
            _read++;
            if (block is not { } kept)
                return;

            Items.Add(kept);
            _indexes[_read] = Items.Count;
        }

        internal int? IndexOf(uint index) => _indexes.TryGetValue(index, out var found) ? found : null;
    }
}
