using ClosedXML.Excel;
using FluentAssertions;
using Xunit;

namespace FluentExcel.Tests;

public class CellValueConverterTests
{
    private enum Status { Active, Inactive }

    [Fact]
    public void ToCellValue_Null_ProducesBlank()
    {
        var result = CellValueConverter.ToCellValue(null);

        result.IsBlank.Should().BeTrue();
    }

    [Fact]
    public void ToCellValue_Enum_FallsBackToStringRepresentation()
    {
        var result = CellValueConverter.ToCellValue(Status.Active);

        result.GetText().Should().Be("Active");
    }

    [Fact]
    public void ToCellValue_Decimal_ProducesNumber()
    {
        var result = CellValueConverter.ToCellValue(12.5m);

        result.IsNumber.Should().BeTrue();
        result.GetNumber().Should().Be(12.5);
    }

    [Fact]
    public void ToCellValue_String_ProducesText()
    {
        var result = CellValueConverter.ToCellValue("hello");

        result.GetText().Should().Be("hello");
    }
}
