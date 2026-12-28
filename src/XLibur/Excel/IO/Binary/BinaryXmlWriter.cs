using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using System.Xml;
using XLibur.Excel.Coordinates;
using XLibur.Utils;

namespace XLibur.Excel.IO.Binary;

/// <summary>
/// Writes the XML of one converted part. Every text is escaped as the format escapes it
/// (<see cref="XmlEncoder"/>).
/// </summary>
internal sealed class BinaryXmlWriter : IDisposable
{
    internal const string MainNamespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private const string FontDescentPrefix = "x14ac";
    private const string FontDescentNamespace = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac";
    internal const string X14Namespace = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
    internal const string XmNamespace = "http://schemas.microsoft.com/office/excel/2006/main";
    private const string RelationshipsNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    private readonly XmlWriter _writer;
    private readonly string _partName;

    /// <summary>For each open element, the record that ends it.</summary>
    private readonly Stack<int> _endRecords = [];

    internal BinaryXmlWriter(Stream stream, string partName)
    {
        _partName = partName;
        _writer = XmlWriter.Create(stream, new XmlWriterSettings
        {
            Encoding = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false),
            CloseOutput = false,
            NewLineHandling = NewLineHandling.Entitize,
        });
    }

    public void Dispose() => _writer.Dispose();

    internal void StartRoot(string name, string ns = MainNamespace)
    {
        _writer.WriteStartDocument(standalone: true);
        if (ns == MainNamespace)
        {
            _writer.WriteStartElement(name, ns);
        }
        else
        {
            _writer.WriteStartElement("xm", name, ns);
            _writer.WriteAttributeString("xmlns", MainNamespace);
        }

        _writer.WriteAttributeString("xmlns", "r", null, RelationshipsNamespace);
    }

    /// <summary>
    /// Declares, on the root, the namespace of <see cref="FontDescent"/> as one an older reader may ignore.
    /// </summary>
    internal void DeclareFontDescent()
    {
        const string compatibilityNamespace = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        _writer.WriteAttributeString("mc", "Ignorable", compatibilityNamespace, FontDescentPrefix);
        _writer.WriteAttributeString("xmlns", FontDescentPrefix, null, FontDescentNamespace);
    }

    /// <summary>Writes the distance from the bottom of a row to the baseline of its text.</summary>
    internal void FontDescent(double points) =>
        _writer.WriteAttributeString(FontDescentPrefix, "dyDescent", FontDescentNamespace,
            points.ToString("R", CultureInfo.InvariantCulture));

    internal void EndDocument() => _writer.WriteEndDocument();

    internal void Start(string name) => _writer.WriteStartElement(name, MainNamespace);

    internal void Start(string prefix, string name, string ns) => _writer.WriteStartElement(prefix, name, ns);

    /// <summary>Starts an element of the Excel 2010 extensions.</summary>
    internal void StartX14(string name) => _writer.WriteStartElement("x14", name, X14Namespace);

    /// <summary>Writes an element of the extensions that holds a formula or a list of ranges.</summary>
    internal void ElementXm(string name, string text)
    {
        _writer.WriteStartElement("xm", name, XmNamespace);
        Text(text);
        End();
    }

    internal void End() => _writer.WriteEndElement();

    /// <summary>Starts an element that the record <paramref name="endRecord"/> ends.</summary>
    internal void Open(string name, int endRecord)
    {
        Start(name);
        _endRecords.Push(endRecord);
    }

    /// <summary>Starts an element of the extensions that the record <paramref name="endRecord"/> ends.</summary>
    internal void OpenX14(string name, int endRecord)
    {
        StartX14(name);
        _endRecords.Push(endRecord);
    }

    /// <summary>Ends the element <see cref="Open"/> started for <paramref name="endRecord"/>.</summary>
    internal void Close(int endRecord)
    {
        if (!_endRecords.TryPop(out var expected) || expected != endRecord)
            throw PartStructureException.MalformedBinaryPart(_partName, "its records do not nest");

        End();
    }

    internal void Empty(string name)
    {
        Start(name);
        End();
    }

    internal void Element(string name, string text)
    {
        Start(name);
        Text(text);
        End();
    }

    internal void Text(string text)
    {
        if (text.Length > 0 && (IsSpace(text[0]) || IsSpace(text[^1])))
            _writer.WriteAttributeString("xml", "space", null, "preserve");

        _writer.WriteString(XmlEncoder.EncodeString(text));

        static bool IsSpace(char c) => c is ' ' or '\t' or '\n' or '\r';
    }

    /// <summary>Writes an attribute, unless there is no value for it.</summary>
    internal void Attribute(string name, string? value)
    {
        if (value is not null)
            _writer.WriteAttributeString(name, XmlEncoder.EncodeString(value));
    }

    internal void Attribute(string name, long value) =>
        _writer.WriteAttributeString(name, value.ToString(CultureInfo.InvariantCulture));

    internal void Attribute(string name, double value) =>
        _writer.WriteAttributeString(name, value.ToString("R", CultureInfo.InvariantCulture));

    internal void Attribute(string name, Area value) => _writer.WriteAttributeString(name, value.ToString());

    internal void Attribute(string name, Area[] value) =>
        _writer.WriteAttributeString(name, string.Join(' ', value));

    /// <summary>Writes a logical attribute, unless its value is the one it has when it is left out.</summary>
    internal void Flag(string name, bool value, bool defaultValue = false)
    {
        if (value != defaultValue)
            _writer.WriteAttributeString(name, value ? "1" : "0");
    }

    /// <summary>Writes the index of a differential format, unless there is none.</summary>
    internal void FormatIndex(string name, uint index)
    {
        if (index <= int.MaxValue)
            Attribute(name, index);
    }

    internal void RelationshipId(string id) => _writer.WriteAttributeString("r", "id", RelationshipsNamespace, id);

    /// <summary>The name an enumeration of the format has for a number, or null for a number it lacks.</summary>
    internal static string? NameOf(string[] names, uint value) => value < (uint)names.Length ? names[value] : null;
}
