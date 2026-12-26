using System.Text.RegularExpressions;
using XLibur.Utils;

namespace XLibur.Excel.IO;

/// <summary>
/// The <c>name</c> of a <c>tableColumn</c> as Excel writes it: escaped as any other text
/// (<see cref="XmlEncoder"/>), and each line break is <c>_x000a_</c>.
/// </summary>
/// <remarks>
/// A line break of any kind encodes the same way, and decodes as LF, the line break a header cell's
/// text loads with. So the name and its header cell agree after a load on every OS (#1156).
/// </remarks>
internal static partial class TableColumnName
{
    internal static string Encode(string name) => XmlEncoder.EncodeColumnName(LineBreak().Replace(name, "\n"));

    internal static string Decode(string name) => XmlEncoder.DecodeString(name);

    [GeneratedRegex(@"\r\n|\r|\n")]
    private static partial Regex LineBreak();
}
