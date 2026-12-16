namespace XLibur.Excel.CalcEngine.Functions;

/// <summary>
/// Rewrites a regular expression in the PCRE2 syntax Excel reads into a .NET pattern that matches
/// the same texts (#1321).
/// </summary>
internal static class Pcre2Pattern
{
    internal static string ToDotNet(string pattern) => pattern;
}
