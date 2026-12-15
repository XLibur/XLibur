namespace XLibur.Excel.CalcEngine;

/// <summary>
/// What Excel checks as it reads an argument of an Analysis ToolPak function. A value that fails
/// the check decides the result, whatever the arguments read after it hold.
/// </summary>
internal enum ArgumentKind
{
    /// <summary>A number. Its range is checked after every argument is read.</summary>
    Number,

    /// <summary>A serial date of the workbook's date system, <c>#NUM!</c> outside it.</summary>
    Date,

    /// <summary>A day count basis, <c>#NUM!</c> below 0 or from 5 up.</summary>
    Basis,

    /// <summary>The digits a base conversion pads to, <c>#NUM!</c> unless it truncates to 1 to 10.</summary>
    Places,

    /// <summary>The suffix of COMPLEX, <c>#VALUE!</c> unless it is i, j or empty.</summary>
    Suffix,

    /// <summary>A text the function parses itself, such as a unit of CONVERT or the digits of HEX2BIN.</summary>
    Text,
}

/// <summary>
/// One argument in the order Excel reads the arguments of a function. See
/// <see cref="FunctionRegistry.RegisterStrictNumeric(string,int,int,CalcEngineFunction,ArgumentRead[],FunctionFlags,AllowRange,int[])"/>.
/// </summary>
internal readonly record struct ArgumentRead(int Index, ArgumentKind Kind)
{
    public static ArgumentRead AsNumber(int index) => new(index, ArgumentKind.Number);

    public static ArgumentRead AsDate(int index) => new(index, ArgumentKind.Date);

    public static ArgumentRead AsBasis(int index) => new(index, ArgumentKind.Basis);

    public static ArgumentRead AsPlaces(int index) => new(index, ArgumentKind.Places);

    public static ArgumentRead AsSuffix(int index) => new(index, ArgumentKind.Suffix);

    public static ArgumentRead AsText(int index) => new(index, ArgumentKind.Text);

    /// <summary>
    /// Whether <paramref name="value"/> ends the read with <paramref name="error"/>. An error is
    /// itself, and a logical value is <c>#VALUE!</c> for every kind.
    /// </summary>
    public bool Rejects(CalcContext ctx, ScalarValue value, out XLError error)
    {
        if (value.TryPickError(out error))
            return true;

        error = XLError.IncompatibleValue;
        if (value.IsLogical)
            return true;

        if (Kind == ArgumentKind.Text)
            return false;

        if (Kind == ArgumentKind.Suffix)
            return !value.IsBlank && !(value.IsText && value.GetText() is "" or "i" or "j");

        if (!value.ToNumber(ctx).TryPickT0(out var number, out error))
            return true;

        error = XLError.NumberInvalid;
        return Kind switch
        {
            ArgumentKind.Date => number < 0 || number >= ctx.DateSystemUpperLimit,
            ArgumentKind.Basis => number is < 0 or >= 5,
            ArgumentKind.Places => number is < 1 or >= 11,
            _ => false,
        };
    }
}
