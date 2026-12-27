using System.Collections.Generic;

namespace XLibur.Excel.IO.Binary;

/// <summary>Writes the parts that hold text alone: the shared strings and the comments of a sheet.</summary>
internal static class BinaryTextPartConverter
{
    internal static void ConvertSharedStrings(BinaryRecordReader reader, BinaryXmlWriter xml, IReadOnlyList<BinaryFont> fonts)
    {
        xml.StartRoot("sst");
        while (reader.Read())
        {
            if (reader.Type != BinaryRecordType.SSTItem)
                continue;

            var record = reader.Record;
            xml.Start("si");
            BinaryRichText.Write(ref record, xml, fonts);
            xml.End();
        }

        xml.EndDocument();
    }

    internal static void ConvertComments(BinaryRecordReader reader, BinaryXmlWriter xml, IReadOnlyList<BinaryFont> fonts)
    {
        xml.StartRoot("comments");
        xml.Start("authors");
        var isInList = false;
        while (reader.Read())
        {
            var record = reader.Record;
            switch (reader.Type)
            {
                case BinaryRecordType.CommentAuthor when !isInList:
                    xml.Element("author", record.Text());
                    break;
                case BinaryRecordType.BeginComment:
                    if (!isInList)
                    {
                        isInList = true;
                        xml.End();
                        xml.Start("commentList");
                    }

                    ConvertComment(reader, xml, fonts);
                    break;
            }
        }

        if (!isInList)
        {
            xml.End();
            xml.Empty("commentList");
        }

        xml.EndDocument();
    }

    private static void ConvertComment(BinaryRecordReader reader, BinaryXmlWriter xml, IReadOnlyList<BinaryFont> fonts)
    {
        var record = reader.Record;
        xml.Start("comment");
        var author = record.UInt32();
        xml.Attribute("ref", record.Range());
        xml.Attribute("authorId", author);
        xml.Start("text");
        if (reader.Read() && reader.Type == BinaryRecordType.CommentText)
        {
            record = reader.Record;
            BinaryRichText.Write(ref record, xml, fonts);
        }

        xml.End();
        xml.End();
    }
}
