using System.Threading.Tasks;
using XLibur.Excel.CalcEngine.Functions;

namespace XLibur.Tests.Excel.CalcEngine;

/// <summary>
/// How TEXT reads the date and time tokens of a format (#1229, #1244). What Excel shows for these
/// formats is checked by the conformance corpus, in <c>text.tsv</c>.
/// </summary>
public class DateFormatShapeTests
{
    [Test]
    [Arguments("[h]")]
    [Arguments("[MM]")]
    [Arguments("[sss]")]
    [Arguments("[h];@")]
    [Arguments("[h];[m]")]
    [Arguments("[Red][h]")]
    [Arguments("[>0][h]")]
    [Arguments("\"day\"[h]")]
    [Arguments("[h] \\h")]
    [Arguments("[h]_)")]
    [Arguments("*-[h]")]
    public async Task One_elapsed_token_alone_is_elapsed_only(string format)
    {
        await Assert.That(DateFormatShape.Of(format)).IsEqualTo(new DateFormatShape(HasSubSeconds: false, IsElapsedOnly: true));
    }

    [Test]
    [Arguments("[h]:mm")]
    [Arguments("[h] yyyy")]
    [Arguments("[h] AM/PM")]
    [Arguments("0 [h]")]
    [Arguments("[h];0")]
    [Arguments("[h][m]")]
    [Arguments("[hm]")]
    [Arguments("[]")]
    [Arguments("yyyy-mm-dd")]
    [Arguments("\"[h]")]
    public async Task Another_date_token_or_a_number_is_not_elapsed_only(string format)
    {
        await Assert.That(DateFormatShape.Of(format)).IsEqualTo(new DateFormatShape(HasSubSeconds: false, IsElapsedOnly: false));
    }

    [Test]
    [Arguments("hh:mm:ss.0")]
    [Arguments("[h].00")]
    public async Task Fractions_of_a_second_are_sub_seconds(string format)
    {
        await Assert.That(DateFormatShape.Of(format)).IsEqualTo(new DateFormatShape(HasSubSeconds: true, IsElapsedOnly: false));
    }

    [Test]
    public async Task A_quoted_fraction_is_not_sub_seconds()
    {
        await Assert.That(DateFormatShape.Of("hh:mm:ss\".0\"").HasSubSeconds).IsFalse();
    }
}
