using System.Collections.Generic;

namespace XLibur.Excel.IO.Binary;

/// <summary>
/// A relationship of a part, to a part of the package or to something outside it. <c>PartName</c> is the
/// part it leads to, or null when that is outside the package.
/// </summary>
internal sealed record BinaryPartRelationship(string Id, string Type, string Target, bool IsExternal, string? PartName);

/// <summary>The relationships a converted part keeps: all but those to a part that is not converted.</summary>
internal sealed class BinaryPartRelationships
{
    private readonly Dictionary<string, BinaryPartRelationship> _byId = [];

    internal IEnumerable<BinaryPartRelationship> All => _byId.Values;

    internal void Add(BinaryPartRelationship relationship) => _byId.TryAdd(relationship.Id, relationship);

    /// <summary>The id to write for one a record names, or null when it leads nowhere any more.</summary>
    internal string? Find(string? id) => id is not null && _byId.ContainsKey(id) ? id : null;

    internal BinaryPartRelationship? Get(string id) => _byId.GetValueOrDefault(id);
}
