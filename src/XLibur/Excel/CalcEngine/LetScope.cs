using System;

namespace XLibur.Excel.CalcEngine;

/// <summary>
/// The names the <c>LET</c> calls around the node being visited have bound, innermost first: one
/// link per name, pointing at the names bound before it (#847, spec 08 phase 1).
/// </summary>
/// <typeparam name="TValue">
/// What a name stands for: its value for <see cref="CalculationVisitor"/>, the areas it refers to for
/// <see cref="DependenciesVisitor"/>.
/// </typeparam>
/// <remarks>
/// <para>
/// What a link binds is never changed, so a <c>LET</c> leaves its scope by putting back the link it started
/// from, and an inner binding of a name hides an outer one only while the inner <c>LET</c> is
/// visited. A name is looked up in the scope before the defined names, as in Excel.
/// </para>
/// <para>
/// Names compare in any case, without the <c>_xlpm.</c> prefix a file writes them with, so a formula
/// loaded from a file and the same formula typed through the API bind alike.
/// </para>
/// </remarks>
internal sealed class LetScope<TValue>
{
    private const string ParameterPrefix = "_xlpm.";
    private const string OptionalParameterPrefix = "_xlop.";

    private readonly string _name;

    /// <param name="name">The name, as the formula writes it.</param>
    /// <param name="value">What the name stands for.</param>
    /// <param name="outer">The names bound before it.</param>
    /// <param name="text">The parsed text a <c>LET</c> binds the name to, null for a parameter.</param>
    internal LetScope(string name, TValue value, LetScope<TValue>? outer, ValueNode? text = null)
    {
        _name = BareName(name);
        Value = value;
        Outer = outer;
        Text = text;
    }

    internal TValue Value { get; }

    /// <summary>The names bound before this one, which <see cref="Text"/> can use.</summary>
    internal LetScope<TValue>? Outer { get; }

    /// <summary>
    /// The parsed text a <c>LET</c> binds the name to, which <see cref="WrittenShape"/> reads. Null for a
    /// parameter of a <c>LAMBDA</c>, as Excel does not look at the argument of a call.
    /// </summary>
    internal ValueNode? Text { get; }

    /// <summary>The answer of <see cref="WrittenShape"/> for the name, null until it is asked.</summary>
    internal bool? IsOneCellOrValue { get; set; }

    /// <summary>Whether <see cref="WrittenShape"/> cannot tell the size of what the name gives, null until it is asked.</summary>
    internal bool? IsOfUnknownShape { get; set; }

    /// <summary>Finds the value the innermost binding of <paramref name="name"/> gives it.</summary>
    internal bool TryGetValue(string name, out TValue value)
    {
        var binding = Find(name);
        value = binding is null ? default! : binding.Value;
        return binding is not null;
    }

    /// <summary>The innermost binding of <paramref name="name"/>, or null.</summary>
    internal LetScope<TValue>? Find(string name)
    {
        var bare = BareName(name);
        for (var scope = this; scope is not null; scope = scope.Outer)
        {
            if (string.Equals(scope._name, bare, StringComparison.OrdinalIgnoreCase))
                return scope;
        }

        return null;
    }

    /// <summary>Whether a parameter, as the formula writes it, is optional: <c>_xlop.y</c>.</summary>
    internal static bool IsOptionalParameter(string name) =>
        name.StartsWith(OptionalParameterPrefix, StringComparison.OrdinalIgnoreCase);

    /// <summary>Whether two names, as formulas write them, are the same name.</summary>
    internal static bool IsSameName(string name, string other) =>
        string.Equals(BareName(name), BareName(other), StringComparison.OrdinalIgnoreCase);

    private static string BareName(string name) =>
        name.StartsWith(ParameterPrefix, StringComparison.OrdinalIgnoreCase) || IsOptionalParameter(name)
            ? name[ParameterPrefix.Length..]
            : name;
}
