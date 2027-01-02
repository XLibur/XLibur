namespace XLibur.Excel.CalcEngine;

/// <summary>What a name in a typed formula means in the workbook.</summary>
internal enum NameMeaning
{
    Nothing,
    DefinedName,
    Table,
}

/// <summary>Finds what a name in a typed formula means.</summary>
/// <param name="sheet">The sheet before the name, or <c>null</c> for a name without one.</param>
/// <param name="name">The name.</param>
internal delegate NameMeaning NameLookup(string? sheet, string name);
