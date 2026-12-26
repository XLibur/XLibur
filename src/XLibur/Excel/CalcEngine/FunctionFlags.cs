using System;

namespace XLibur.Excel.CalcEngine;

/// <summary>
/// Function flags that indicate what does function do. It is used by CalcEngine for calculation
/// chain and formula execution.
/// </summary>
[Flags]
internal enum FunctionFlags
{
    /// <summary>
    /// Function that takes an input and returns an output. It is designed for a single value argument.
    /// If a scalar function is used for array formula or dynamic array formula, the function is called for each element separately.
    /// </summary>
#pragma warning disable S2346
    Scalar = 0,
#pragma warning restore S2346

    /// <summary>
    /// Non-scalar function. At least one of the arguments of the function accepts a range. It means that
    /// implicit intersection works differently.
    /// </summary>
    Range = 1,

    /// <summary>
    /// Function has side effects, e.g., it changes something.
    /// </summary>
    /// <example>HYPERLINK</example>
    SideEffect = 2,

    /// <summary>
    /// Function returns array. Functions without this flag return a scalar value.
    /// CalcEngine treats such functions differently for array formulas.
    /// </summary>
    ReturnsArray = 4,

    /// <summary>
    /// Function is not deterministic.
    /// </summary>
    /// <example>RAND(), DATE()</example>
    Volatile = 8,

    /// <summary>
    /// The function is a future function (i.e., functions not present in Excel 2007). Future
    /// functions are displayed to the user with a name (e.g. <c>SEC</c>), but are actually
    /// stored in the workbook with a prefix <c>_xlfn</c> (e.g. <c>_xlfn.SEC</c>).
    /// The prefix is there for backwards compatibility, to not clash with user-defined
    /// functions and other such reasons. See [MS-XLSX] 2.3.3 for a complete list.
    /// </summary>
    Future = 16,

    /// <summary>
    /// The function sees a function value, a <c>LAMBDA</c>, as it is, rather than as the <c>#VALUE!</c>
    /// it reads as: <c>ISERROR</c> is FALSE for one, and <c>IFERROR</c> gives it (#868). A function value
    /// is no element of an array, so in an array formula a call that is passed one is made once, with
    /// the arguments as they are.
    /// </summary>
    TakesFunctionValue = 32,

    /// <summary>
    /// The function returns a reference, and lifted over an array it gives an array of the references
    /// (<see cref="ArrayOfReferences"/>), not of their values. <c>INDIRECT</c> does; <c>INDEX</c>
    /// lifted in a dynamic array formula gives values.
    /// </summary>
    ReturnsReference = 64,

    /// <summary>
    /// Each range parameter of the function takes only a reference, so an
    /// <see cref="ArrayOfReferences"/> there lifts the function, which runs once for each reference:
    /// <c>SUMIF</c>, <c>SUBTOTAL</c>, <c>RANK</c>. <c>SUM</c> reads the values of the array instead.
    /// </summary>
    TakesReferences = 128,

    /// <summary>
    /// The function gives one of its arguments, an element of an array or the result of a
    /// <c>LAMBDA</c> as it is, so a missing one stays missing (<see cref="AnyValue.Missing"/>):
    /// <c>IF</c>, <c>CHOOSE</c>, <c>IFERROR</c>, <c>IFNA</c>, <c>INDEX</c>, <c>VLOOKUP</c>,
    /// <c>HLOOKUP</c>, <c>LOOKUP</c>, <c>XLOOKUP</c> and <c>REDUCE</c>. Any other function gives a
    /// missing value as 0, as Excel gives <c>IFS</c> and <c>SWITCH</c>.
    /// </summary>
    ReturnsMissing = 256,

    /// <summary>
    /// Lifted in a dynamic array formula, or in an array formula over several cells that is
    /// evaluated whole, the function gives <c>#VALUE!</c> for an element when it was given a
    /// reference where it takes an array and its result is not an error, as <c>TAKE(A1:A3,{1})</c>
    /// is in Excel. Given an array instead, the element keeps the top-left value, as <c>INDEX</c>
    /// and <c>XLOOKUP</c> lifted over a range do. A normal or array formula gives the range of each
    /// element instead, as <c>OFFSET</c> does (<c>FunctionDefinition.GivesReferencesWhenLifted</c>).
    /// </summary>
    NoReferenceWhenLifted = 512,

    /// <summary>
    /// Given an <see cref="ArrayOfReferences"/>, the function reads the top-left cell of each
    /// element, as Excel's <c>SUM</c>, <c>MAX</c> and <c>N</c> do: <c>SUM(INDIRECT({"A1";"B2"}))</c>
    /// adds A1 and B2. Any other function reads each element as <c>#VALUE!</c>, as <c>MEDIAN</c> and
    /// <c>CONCAT</c> do in Excel.
    /// </summary>
    ReadsReferencedCells = 1024,

    /// <summary>
    /// The function reads the top-left cell of a range, wherever the formula is, and so of each element of
    /// an <see cref="ArrayOfReferences"/>, where <c>SUM</c> reads the cell the formula reduces the range to
    /// (<see cref="ArrayOfReferences.CellValuesIn"/>): <c>N</c> and <c>T</c> do (#1507).
    /// </summary>
    ReadsTopLeftCell = 2048,

    /// <summary>
    /// Lifted over an array, the function reads the arrays it takes once, for the first element that is no
    /// error (<see cref="FunctionDefinition.ElementWithoutArrays"/>): over K1:K3, <c>{=UNIQUE(A1:A3,{"x";FALSE;FALSE})}</c>
    /// is <c>#VALUE!</c>, A1 and 0 (#1222).
    /// </summary>
    ReadsArraysOnce = 4096,

    /// <summary>
    /// Lifted over an array, the function gives a range or a slice for each element, which the formula reduces
    /// as it reduces a range: in K1 <c>=SUM(INDEX(A1:B3,N(IF(1,{1;2})),0))</c> is <c>#VALUE!</c>, and over K1:L1
    /// the array formula adds A1:A2 and B1:B2 (#1222).
    /// </summary>
    ReducesLiftedElement = 8192
}
