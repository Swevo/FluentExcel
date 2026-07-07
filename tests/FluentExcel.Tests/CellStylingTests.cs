using ClosedXML.Excel;
using FluentAssertions;
using Xunit;

namespace FluentExcel.Tests;

public class CellStylingTests
{
    private static IXLWorksheet BuildAndReload(Action<Fluent.RowBuilder> buildRow)
    {
        using var document = Document.Create(workbook =>
        {
            workbook.Sheet("Data", sheet => sheet.Row(buildRow));
        });

        var stream = new MemoryStream(document.ToByteArray());
        var workbook = new XLWorkbook(stream);
        return workbook.Worksheet("Data");
    }

    [Fact]
    public void Bold_AppliesBoldFont()
    {
        var sheet = BuildAndReload(row => row.Cell("Header").Bold());

        sheet.Cell(1, 1).Style.Font.Bold.Should().BeTrue();
    }

    [Fact]
    public void Italic_AppliesItalicFont()
    {
        var sheet = BuildAndReload(row => row.Cell("Note").Italic());

        sheet.Cell(1, 1).Style.Font.Italic.Should().BeTrue();
    }

    [Fact]
    public void Background_AppliesFillColor()
    {
        var sheet = BuildAndReload(row => row.Cell("Highlighted").Background("#FFFF00"));

        sheet.Cell(1, 1).Style.Fill.BackgroundColor.Should().Be(ColorHelper.Parse("#FFFF00"));
    }

    [Fact]
    public void NumberFormat_AppliesFormatString()
    {
        var sheet = BuildAndReload(row => row.Cell(1234.5).NumberFormat("#,##0.00"));

        sheet.Cell(1, 1).Style.NumberFormat.Format.Should().Be("#,##0.00");
    }

    [Fact]
    public void AlignRight_AppliesRightAlignment()
    {
        var sheet = BuildAndReload(row => row.Cell("Total").AlignRight());

        sheet.Cell(1, 1).Style.Alignment.Horizontal.Should().Be(XLAlignmentHorizontalValues.Right);
    }

    [Fact]
    public void Border_AppliesOutsideBorder()
    {
        var sheet = BuildAndReload(row => row.Cell("Boxed").Border());

        sheet.Cell(1, 1).Style.Border.TopBorder.Should().Be(XLBorderStyleValues.Thin);
    }
}
