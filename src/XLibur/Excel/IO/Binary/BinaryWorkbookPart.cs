using System;
using System.Collections.Generic;
using System.Linq;
using XLibur.Excel.Coordinates;

namespace XLibur.Excel.IO.Binary;

/// <summary>
/// The workbook part of an .xlsb. It is read before any other part, because the formulas of all of them
/// name the sheets and the defined names it lists, and written once the tables are known too.
/// </summary>
internal sealed class BinaryWorkbookPart
{
    private const int BuiltInName = 0x20;
    private const int FutureFunctionName = 0x20000;

    private static readonly string[] SheetStates = ["visible", "hidden", "veryHidden"];
    private static readonly string[] CalculationModes = ["manual", "auto", "autoNoTable"];

    private readonly List<(int Type, byte[] Data)> _records = [];
    private readonly List<string> _externalLinkIds = [];
    private string _partName = "";

    internal BinaryFormulaContext Context { get; } = new();

    /// <summary>The relationship of each external link, in the order formulas number them from 1.</summary>
    internal IReadOnlyList<string> ExternalLinkIds => _externalLinkIds;

    internal static BinaryWorkbookPart Read(BinaryRecordReader reader)
    {
        var part = new BinaryWorkbookPart { _partName = reader.PartName };
        while (reader.Read())
        {
            var record = reader.Record;
            switch (reader.Type)
            {
                case BinaryRecordType.BundleSh:
                    _ = record.Bytes(8);
                    _ = record.NullableText();
                    part.Context.SheetNames.Add(record.Text());
                    break;
                case BinaryRecordType.SupSelf:
                    part.Context.Links.Add(new BinaryLink(BinaryLinkKind.ThisWorkbook));
                    continue;
                case BinaryRecordType.SupSame:
                    part.Context.Links.Add(new BinaryLink(BinaryLinkKind.SameSheet));
                    continue;
                case BinaryRecordType.SupAddin:
                    part.Context.Links.Add(new BinaryLink(BinaryLinkKind.AddIn));
                    continue;
                case BinaryRecordType.SupBookSrc:
                    part._externalLinkIds.Add(record.Text());
                    part.Context.Links.Add(new BinaryLink(BinaryLinkKind.External, part._externalLinkIds.Count));
                    continue;
                case BinaryRecordType.PlaceholderName when part.Context.Links.Count > 0:
                    part.Context.Links[^1].Names.Add(record.Text());
                    continue;
                case BinaryRecordType.ExternSheet:
                    part.ReadSheetSpans(ref record);
                    continue;
                case BinaryRecordType.Name:
                    part.ReadName(record);
                    break;
                case BinaryRecordType.FileVersion or BinaryRecordType.WbProp or BinaryRecordType.CalcProp
                    or BinaryRecordType.BookView or BinaryRecordType.FileSharing or BinaryRecordType.FileSharingIso
                    or BinaryRecordType.BookProtection or BinaryRecordType.BookProtectionIso:
                    break;
                default:
                    continue;
            }

            part._records.Add((reader.Type, reader.Record.Bytes((uint)reader.Record.Remaining).ToArray()));
        }

        return part;
    }

    internal void Write(BinaryXmlWriter xml, BinaryPartRelationships relationships, BinaryFormulaReader formulas)
    {
        xml.StartRoot("workbook");
        if (TryGet(BinaryRecordType.FileVersion, out var record))
            WriteFileVersion(ref record, xml);

        WriteFileSharing(xml);
        if (TryGet(BinaryRecordType.WbProp, out record))
        {
            var flags = record.UInt32();
            var themeVersion = record.UInt32();
            xml.Start("workbookPr");
            xml.Flag("date1904", (flags & 1) != 0);
            var codeName = record.NullableText();
            if (!string.IsNullOrEmpty(codeName))
                xml.Attribute("codeName", codeName);

            xml.Flag("filterPrivacy", (flags & 8) != 0);
            if (themeVersion != 0)
                xml.Attribute("defaultThemeVersion", themeVersion);

            xml.End();
        }

        WriteProtection(xml);
        WriteViews(xml);
        WriteSheets(xml, relationships);
        WriteExternalReferences(xml, relationships);
        WriteDefinedNames(xml, formulas);
        if (TryGet(BinaryRecordType.CalcProp, out record))
            WriteCalculation(ref record, xml);

        xml.EndDocument();
    }

    /// <summary>The hash of a password with its salt and the name of the algorithm, as attributes.</summary>
    internal static void WritePasswordHash(ref BinaryRecord record, BinaryXmlWriter xml, uint spinCount,
        string prefix = "")
    {
        var hash = record.Bytes(record.UInt32());
        var salt = record.Bytes(record.UInt32());
        var algorithm = record.NullableText();
        if (hash.IsEmpty)
            return;

        xml.Attribute(Named("algorithmName"), algorithm);
        xml.Attribute(Named("hashValue"), Convert.ToBase64String(hash));
        xml.Attribute(Named("saltValue"), Convert.ToBase64String(salt));
        xml.Attribute(Named("spinCount"), spinCount);

        string Named(string name) => prefix.Length == 0 ? name : prefix + char.ToUpperInvariant(name[0]) + name[1..];
    }

    private void ReadSheetSpans(ref BinaryRecord record)
    {
        var count = record.Count(itemLength: 12);
        for (var i = 0; i < count; i++)
        {
            var link = record.UInt32();
            if (link >= (uint)Context.Links.Count)
                throw record.Malformed("a reference goes through a link the workbook does not have");

            Context.SheetSpans.Add(new BinarySheetSpan((int)link, record.Int32(), record.Int32()));
        }
    }

    private void ReadName(BinaryRecord record)
    {
        var flags = record.UInt32();
        _ = record.Byte();
        var sheet = record.Int32();
        Context.DefinedNames.Add(new BinaryDefinedName(NameText(ref record, flags), sheet >= 0 ? sheet : null));
    }

    /// <summary>The name as the XML has it, where one that Excel defines, such as a print area, has a prefix.</summary>
    private static string NameText(ref BinaryRecord record, uint flags) =>
        (flags & BuiltInName) != 0 ? "_xlnm." + record.Text() : record.Text();

    private bool TryGet(int type, out BinaryRecord record)
    {
        var data = _records.Find(kept => kept.Type == type).Data;
        record = new BinaryRecord(data, _partName);
        return data is not null;
    }

    private IEnumerable<byte[]> All(int type) => _records.Where(record => record.Type == type).Select(record => record.Data);

    private static void WriteFileVersion(ref BinaryRecord record, BinaryXmlWriter xml)
    {
        const int guidLength = 16;
        _ = record.Bytes(guidLength);
        xml.Start("fileVersion");
        xml.Attribute("appName", record.NullableText());
        xml.Attribute("lastEdited", record.NullableText());
        xml.Attribute("lowestEdited", record.NullableText());
        xml.Attribute("rupBuild", record.NullableText());
        xml.End();
    }

    private void WriteFileSharing(BinaryXmlWriter xml)
    {
        if (TryGet(BinaryRecordType.FileSharingIso, out var iso))
        {
            var spinCount = iso.UInt32();
            xml.Start("fileSharing");
            xml.Flag("readOnlyRecommended", iso.UInt16() != 0);
            xml.Attribute("userName", iso.NullableText());
            WritePasswordHash(ref iso, xml, spinCount);
            xml.End();
        }
        else if (TryGet(BinaryRecordType.FileSharing, out var record))
        {
            xml.Start("fileSharing");
            xml.Flag("readOnlyRecommended", record.UInt16() != 0);
            var password = record.UInt16();
            xml.Attribute("userName", record.NullableText());
            if (password != 0)
                xml.Attribute("reservationPassword", password.ToString("X4"));

            xml.End();
        }
    }

    private void WriteProtection(BinaryXmlWriter xml)
    {
        if (TryGet(BinaryRecordType.BookProtectionIso, out var iso))
        {
            var spinCount = iso.UInt32();
            var revisionSpinCount = iso.UInt32();
            xml.Start("workbookProtection");
            WriteLocks(iso.UInt16());
            WritePasswordHash(ref iso, xml, spinCount, "workbook");
            WritePasswordHash(ref iso, xml, revisionSpinCount, "revisions");
            xml.End();
        }
        else if (TryGet(BinaryRecordType.BookProtection, out var record))
        {
            var password = record.UInt16();
            var revisionPassword = record.UInt16();
            var locks = record.UInt16();
            if (password == 0 && revisionPassword == 0 && locks == 0)
                return;

            xml.Start("workbookProtection");
            if (password != 0)
                xml.Attribute("workbookPassword", password.ToString("X4"));
            if (revisionPassword != 0)
                xml.Attribute("revisionsPassword", revisionPassword.ToString("X4"));

            WriteLocks(locks);
            xml.End();
        }

        void WriteLocks(int locks)
        {
            xml.Flag("lockStructure", (locks & 1) != 0);
            xml.Flag("lockWindows", (locks & 2) != 0);
            xml.Flag("lockRevision", (locks & 4) != 0);
        }
    }

    private void WriteViews(BinaryXmlWriter xml)
    {
        var isStarted = false;
        foreach (var data in All(BinaryRecordType.BookView))
        {
            if (!isStarted)
                xml.Start("bookViews");

            isStarted = true;
            var record = new BinaryRecord(data, _partName);
            xml.Start("workbookView");
            xml.Attribute("xWindow", record.Int32());
            xml.Attribute("yWindow", record.Int32());
            xml.Attribute("windowWidth", record.UInt32());
            xml.Attribute("windowHeight", record.UInt32());
            xml.Attribute("tabRatio", record.UInt32());
            xml.Attribute("firstSheet", record.UInt32());
            xml.Attribute("activeTab", record.UInt32());
            var flags = record.Byte();
            if ((flags & 3) != 0)
                xml.Attribute("visibility", (flags & 2) != 0 ? "veryHidden" : "hidden");

            xml.Flag("minimized", (flags & 4) != 0);
            xml.Flag("showHorizontalScroll", (flags & 8) != 0, defaultValue: true);
            xml.Flag("showVerticalScroll", (flags & 0x10) != 0, defaultValue: true);
            xml.Flag("showSheetTabs", (flags & 0x20) != 0, defaultValue: true);
            xml.Flag("autoFilterDateGrouping", (flags & 0x40) != 0, defaultValue: true);
            xml.End();
        }

        if (isStarted)
            xml.End();
    }

    private void WriteSheets(BinaryXmlWriter xml, BinaryPartRelationships relationships)
    {
        xml.Start("sheets");
        foreach (var data in All(BinaryRecordType.BundleSh))
        {
            var record = new BinaryRecord(data, _partName);
            var state = record.UInt32();
            var id = record.UInt32();
            var relationship = record.NullableText();
            xml.Start("sheet");
            xml.Attribute("name", record.Text());
            xml.Attribute("sheetId", id);
            if (state != 0)
                xml.Attribute("state", BinaryXmlWriter.NameOf(SheetStates, state));

            // A sheet of a macro has no part of its own, and says so with an empty relationship.
            xml.RelationshipId(relationships.Find(relationship) ?? "");
            xml.End();
        }

        xml.End();
    }

    private void WriteExternalReferences(BinaryXmlWriter xml, BinaryPartRelationships relationships)
    {
        if (_externalLinkIds.Count == 0)
            return;

        xml.Start("externalReferences");
        foreach (var id in _externalLinkIds)
        {
            xml.Start("externalReference");
            xml.RelationshipId(relationships.Find(id)
                               ?? throw PartStructureException.MalformedBinaryPart(_partName, "an external link has no part"));
            xml.End();
        }

        xml.End();
    }

    private void WriteDefinedNames(BinaryXmlWriter xml, BinaryFormulaReader formulas)
    {
        const uint workbookScope = 0xFFFFFFFF;
        var isStarted = false;
        foreach (var data in All(BinaryRecordType.Name))
        {
            var record = new BinaryRecord(data, _partName);
            var flags = record.UInt32();
            _ = record.Byte();
            var scope = record.UInt32();
            var name = NameText(ref record, flags);
            var formula = formulas.Read(ref record, new Point(1, 1), hasRelativeSheetReferences: true);

            // The names of future functions are names only for the formulas that call them.
            if ((flags & FutureFunctionName) != 0 || formula is null)
                continue;

            if (!isStarted)
                xml.Start("definedNames");

            isStarted = true;
            xml.Start("definedName");
            xml.Attribute("name", name);
            xml.Attribute("comment", record.NullableText());
            xml.Flag("function", (flags & 2) != 0);
            xml.Flag("vbProcedure", (flags & 4) != 0);
            xml.Flag("xlm", (flags & 8) != 0);
            xml.Flag("publishToServer", (flags & 0x8000) != 0);
            xml.Flag("workbookParameter", (flags & 0x10000) != 0);
            if (scope != workbookScope)
                xml.Attribute("localSheetId", scope);

            xml.Flag("hidden", (flags & 1) != 0);
            xml.Text(formula);
            xml.End();
        }

        if (isStarted)
            xml.End();
    }

    private static void WriteCalculation(ref BinaryRecord record, BinaryXmlWriter xml)
    {
        const int automatic = 1;
        const uint defaultIterations = 100;
        const double defaultDelta = 0.001;
        var id = record.UInt32();
        var mode = record.UInt32();
        var iterations = record.UInt32();
        var delta = record.Double();
        _ = record.UInt32();
        var flags = record.UInt16();
        xml.Start("calcPr");
        xml.Attribute("calcId", id);
        if (mode != automatic)
            xml.Attribute("calcMode", BinaryXmlWriter.NameOf(CalculationModes, mode));

        xml.Flag("fullCalcOnLoad", (flags & 1) != 0);
        if ((flags & 2) == 0)
            xml.Attribute("refMode", "R1C1");

        xml.Flag("iterate", (flags & 4) != 0);
        if (iterations != defaultIterations)
            xml.Attribute("iterateCount", iterations);
        if (Math.Abs(delta - defaultDelta) > double.Epsilon)
            xml.Attribute("iterateDelta", delta);

        xml.Flag("fullPrecision", (flags & 8) != 0, defaultValue: true);
        xml.Flag("calcCompleted", (flags & 0x10) == 0, defaultValue: true);
        xml.Flag("calcOnSave", (flags & 0x20) != 0, defaultValue: true);
        xml.Flag("concurrentCalc", (flags & 0x40) != 0, defaultValue: true);
        xml.End();
    }
}
