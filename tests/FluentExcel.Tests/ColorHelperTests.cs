using FluentAssertions;
using Xunit;

namespace FluentExcel.Tests;

public class ColorHelperTests
{
    [Theory]
    [InlineData("#FF0000")]
    [InlineData("FF0000")]
    public void Parse_SixDigitHex_ProducesColor(string value)
    {
        var act = () => ColorHelper.Parse(value);

        act.Should().NotThrow();
    }

    [Fact]
    public void Parse_SameHex_ProducesEqualColors()
    {
        var a = ColorHelper.Parse("#00FF00");
        var b = ColorHelper.Parse("00FF00");

        a.Should().Be(b);
    }

    [Fact]
    public void Parse_InvalidValue_ThrowsFormatException()
    {
        var act = () => ColorHelper.Parse("not-a-color");

        act.Should().Throw<FormatException>();
    }
}
