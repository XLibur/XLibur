using System;
using System.Collections.Generic;
using System.Linq;
using DocumentFormat.OpenXml.Packaging;

namespace XLibur.Excel.IO.Packaging;

/// <summary>
/// Refuses a package whose parts relate to one another in a chain longer than
/// <see cref="MaxLength"/>, before the SDK walks it by recursion.
/// </summary>
/// <remarks>
/// The SDK walks the parts a part relates to by recursion, once for each part along the way: to
/// clone a package (a template open) and to find the parts a part reaches (a save that deletes
/// one). A chain of a few thousand parts, each related to the next, overflowed the stack there,
/// which no caller can catch (#1109). The walk visits each part once, from whichever part it
/// reaches it first, so how deep it goes depends on its order. The check bounds every order: a
/// walk never goes deeper than the longest chain that passes through no part twice.
/// <para>
/// The check loads the relationships of every part. The SDK loads them all anyway the first time
/// a part's content is read, so a package this refuses for a part it cannot load was refused before.
/// </para>
/// </remarks>
internal static class PartChainGuard
{
    /// <summary>The most parts a chain of relationships from the package may pass through.</summary>
    /// <remarks>
    /// A thread with a 256 KB stack overflowed in the SDK's clone of a template at about 235 parts.
    /// The longest chain in the 440 workbooks of the test resources passes through 5 parts, such as
    /// a workbook, a worksheet, its pivot table, the cache definition and its records.
    /// </remarks>
    internal const int MaxLength = 128;

    /// <summary>
    /// Throws <see cref="PartStructureException"/> when a chain of relationships from
    /// <paramref name="document"/> can pass through more than <see cref="MaxLength"/> parts.
    /// </summary>
    internal static void Check(OpenXmlPackage document)
    {
        int longest;
        try
        {
            longest = LongestChain(document);
        }
        catch (InvalidOperationException e)
        {
            // The SDK's way of saying a relationship names a part the package lacks.
            throw PartStructureException.ReferencedPartIsMissing(e);
        }

        if (longest > MaxLength)
            throw PartStructureException.PartChainTooLong(MaxLength);
    }

    /// <summary>
    /// The most parts a chain of relationships from <paramref name="document"/> passes through,
    /// counting each part of a cycle it enters, so never fewer than the longest chain that passes
    /// through no part twice.
    /// </summary>
    /// <remarks>
    /// Tarjan's algorithm, without recursion, finds the parts that relate to one another in a
    /// cycle, each such group after every group it reaches. So when a group is found, the longest
    /// chain beyond each part it relates to outside it is already known.
    /// </remarks>
    private static int LongestChain(OpenXmlPackage document) => new Walk().LongestChain(document);

    /// <summary>One run of Tarjan's algorithm over the parts of a document.</summary>
    private sealed class Walk
    {
        private readonly Dictionary<OpenXmlPart, Node> _nodes = new();

        /// <summary>The parts whose group is not yet found, in the order the walk reached them.</summary>
        private readonly Stack<Node> _open = new();

        /// <summary>The parts from a root to the part the walk is at.</summary>
        private readonly Stack<Node> _path = new();

        internal int LongestChain(OpenXmlPackage document)
        {
            var longest = 0;
            foreach (var root in document.Parts)
            {
                if (!_nodes.TryGetValue(root.OpenXmlPart, out var rootNode))
                    rootNode = Enter(root.OpenXmlPart);

                while (_path.TryPeek(out var node))
                    Step(node);

                longest = Math.Max(longest, rootNode.Longest);
            }

            return longest;
        }

        /// <summary>Follows the next relationship of <paramref name="node"/>, or leaves it when it has none left.</summary>
        private void Step(Node node)
        {
            if (node.NextUnvisited() is { } child)
            {
                if (!_nodes.TryGetValue(child, out var childNode))
                    Enter(child);
                else if (childNode.IsOpen)
                    node.LowLink = Math.Min(node.LowLink, childNode.Index);

                return;
            }

            _path.Pop();
            if (_path.TryPeek(out var parent))
                parent.LowLink = Math.Min(parent.LowLink, node.LowLink);

            if (node.LowLink == node.Index)
                CloseGroup(node);
        }

        private Node Enter(OpenXmlPart part)
        {
            var node = new Node(_nodes.Count, part.Parts.Select(p => p.OpenXmlPart).ToList());
            _nodes.Add(part, node);
            _open.Push(node);
            _path.Push(node);
            return node;
        }

        private void CloseGroup(Node first)
        {
            var group = new List<Node>();
            Node member;
            do
            {
                member = _open.Pop();
                member.IsOpen = false;
                member.Group = first.Index;
                group.Add(member);
            } while (member != first);

            var beyond = 0;
            foreach (var node in group)
            {
                foreach (var related in node.Related)
                {
                    var relatedNode = _nodes[related];
                    if (relatedNode.Group != first.Index)
                        beyond = Math.Max(beyond, relatedNode.Longest);
                }
            }

            foreach (var node in group)
                node.Longest = group.Count + beyond;
        }
    }

    private sealed class Node(int index, List<OpenXmlPart> related)
    {
        private int _followed;

        /// <summary>The order the walk reached the part in.</summary>
        internal int Index { get; } = index;

        /// <summary>The parts this part relates to.</summary>
        internal List<OpenXmlPart> Related { get; } = related;

        /// <summary>The lowest <see cref="Index"/> of an open part this part reaches.</summary>
        internal int LowLink { get; set; } = index;

        /// <summary>Is the part in a group not yet found?</summary>
        internal bool IsOpen { get; set; } = true;

        /// <summary>The <see cref="Index"/> of the first part of its group, once the group is found.</summary>
        internal int Group { get; set; } = -1;

        /// <summary>The most parts a chain from this part passes through, once its group is found.</summary>
        internal int Longest { get; set; }

        /// <summary>The next part this part relates to that the walk has yet to follow, or null.</summary>
        internal OpenXmlPart? NextUnvisited() => _followed < Related.Count ? Related[_followed++] : null;
    }
}
