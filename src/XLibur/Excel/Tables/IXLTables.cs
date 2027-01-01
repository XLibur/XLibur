using System.Collections.Generic;

namespace XLibur.Excel;

public interface IXLTables : IEnumerable<IXLTable>
{
    void Add(IXLTable table);

    /// <summary>
    /// Clears the contents of these tables.
    /// </summary>
    /// <param name="clearOptions">Specify what you want to clear.</param>
    IXLTables Clear(XLClearOptions clearOptions = XLClearOptions.All);

    bool Contains(string name);

    /// <inheritdoc cref="Remove(string)"/>
    /// <param name="index">The position of the table, from 0.</param>
    void Remove(int index);

    /// <summary>
    /// Removes a table and keeps its cells, as "Convert to Range" does in Excel. Each formula that names the
    /// table gets the cells it covered instead, and keeps its value.
    /// </summary>
    /// <param name="name">The name of the table.</param>
    void Remove(string name);

    IXLTable Table(int index);

    IXLTable Table(string name);

    bool TryGetTable(string tableName, out IXLTable? table);
}
