using ClosedXML.Excel;
using FluentAssertions;
using Xunit;

namespace FluentExcel.Tests;

public class DocumentTests
{
    [Fact]
    public void Create_NoSheets_Throws()
    {
        var act = () => Document.Create(_ => { });

        act.Should().Throw<InvalidOperationException>().WithMessage("*at least one Sheet*");
    }

    [Fact]
    public void Create_SingleSheetWithCells_RoundTripsValues()
    {
        using var document = Document.Create(workbook =>
        {
            workbook.Sheet("Data", sheet =>
            {
                sheet.Row(row =>
                {
                    row.Cell("Name");
                    row.Cell("Amount");
                    row.Cell("Active");
                    row.Cell("Created");
                });
                sheet.Row(row =>
                {
                    row.Cell("Widget");
                    row.Cell(19.99);
                    row.Cell(true);
                    row.Cell(new DateTime(2026, 1, 15));
                });
            });
        });

        var bytes = document.ToByteArray();
        bytes.Should().NotBeEmpty();

        using var stream = new MemoryStream(bytes);
        using var workbook = new XLWorkbook(stream);
        var sheet = workbook.Worksheet("Data");

        sheet.Cell(1, 1).GetString().Should().Be("Name");
        sheet.Cell(2, 1).GetString().Should().Be("Widget");
        sheet.Cell(2, 2).GetDouble().Should().Be(19.99);
        sheet.Cell(2, 3).GetBoolean().Should().BeTrue();
        sheet.Cell(2, 4).GetDateTime().Should().Be(new DateTime(2026, 1, 15));
    }

    [Fact]
    public void Create_MultipleSheets_CreatesEachWithCorrectName()
    {
        using var document = Document.Create(workbook =>
        {
            workbook.Sheet("First", sheet => sheet.Row(row => row.Cell("a")));
            workbook.Sheet("Second", sheet => sheet.Row(row => row.Cell("b")));
        });

        using var stream = new MemoryStream(document.ToByteArray());
        using var workbook = new XLWorkbook(stream);

        workbook.Worksheets.Select(w => w.Name).Should().BeEquivalentTo(["First", "Second"]);
    }

    [Fact]
    public void Cell_ObjectOverload_NullProducesBlankCell()
    {
        using var document = Document.Create(workbook =>
        {
            workbook.Sheet("Data", sheet => sheet.Row(row => row.Cell((object?)null)));
        });

        using var stream = new MemoryStream(document.ToByteArray());
        using var workbook = new XLWorkbook(stream);

        workbook.Worksheet("Data").Cell(1, 1).IsEmpty().Should().BeTrue();
    }

    [Fact]
    public void EmptyRow_SkipsARowNumberWithoutWritingContent()
    {
        using var document = Document.Create(workbook =>
        {
            workbook.Sheet("Data", sheet =>
            {
                sheet.Row(row => row.Cell("row1"));
                sheet.EmptyRow();
                sheet.Row(row => row.Cell("row3"));
            });
        });

        using var stream = new MemoryStream(document.ToByteArray());
        using var workbook = new XLWorkbook(stream);
        var sheet = workbook.Worksheet("Data");

        sheet.Cell(1, 1).GetString().Should().Be("row1");
        sheet.Cell(2, 1).IsEmpty().Should().BeTrue();
        sheet.Cell(3, 1).GetString().Should().Be("row3");
    }
}
