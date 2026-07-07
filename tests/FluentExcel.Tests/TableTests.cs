using ClosedXML.Excel;
using FluentAssertions;
using Xunit;

namespace FluentExcel.Tests;

public class TableTests
{
    private sealed record Product(string Name, decimal Price, int Quantity);

    private static readonly List<Product> Products =
    [
        new("Widget", 9.99m, 3),
        new("Gadget", 19.99m, 1),
        new("Gizmo", 4.50m, 10),
    ];

    [Fact]
    public void Table_NoColumns_Throws()
    {
        var act = () => Document.Create(workbook =>
        {
            workbook.Sheet("Data", sheet => sheet.Table(Products, _ => { }));
        });

        act.Should().Throw<InvalidOperationException>().WithMessage("*at least one Column*");
    }

    [Fact]
    public void Table_WritesBoldHeaderRowAndOneDataRowPerItem()
    {
        using var document = Document.Create(workbook =>
        {
            workbook.Sheet("Products", sheet =>
            {
                sheet.Table(Products, table => table
                    .Column("Name", p => p.Name)
                    .Column("Price", p => p.Price)
                    .Column("Quantity", p => p.Quantity));
            });
        });

        using var stream = new MemoryStream(document.ToByteArray());
        using var workbook = new XLWorkbook(stream);
        var sheet = workbook.Worksheet("Products");

        sheet.Cell(1, 1).GetString().Should().Be("Name");
        sheet.Cell(1, 1).Style.Font.Bold.Should().BeTrue();
        sheet.Cell(1, 2).GetString().Should().Be("Price");
        sheet.Cell(1, 3).GetString().Should().Be("Quantity");

        sheet.Cell(2, 1).GetString().Should().Be("Widget");
        sheet.Cell(2, 2).GetDouble().Should().Be(9.99);
        sheet.Cell(2, 3).GetDouble().Should().Be(3);

        sheet.Cell(4, 1).GetString().Should().Be("Gizmo");
    }

    [Fact]
    public void Table_ByDefault_FreezesHeaderRowAndAddsAutoFilter()
    {
        using var document = Document.Create(workbook =>
        {
            workbook.Sheet("Products", sheet =>
            {
                sheet.Table(Products, table => table.Column("Name", p => p.Name));
            });
        });

        using var stream = new MemoryStream(document.ToByteArray());
        using var workbook = new XLWorkbook(stream);
        var sheet = workbook.Worksheet("Products");

        sheet.SheetView.SplitRow.Should().Be(1);
        sheet.AutoFilter.IsEnabled.Should().BeTrue();
    }

    [Fact]
    public void Table_NoFreezeHeaderAndNoAutoFilter_SkipsBoth()
    {
        using var document = Document.Create(workbook =>
        {
            workbook.Sheet("Products", sheet =>
            {
                sheet.Table(Products, table => table
                    .Column("Name", p => p.Name)
                    .NoFreezeHeader()
                    .NoAutoFilter());
            });
        });

        using var stream = new MemoryStream(document.ToByteArray());
        using var workbook = new XLWorkbook(stream);
        var sheet = workbook.Worksheet("Products");

        sheet.SheetView.SplitRow.Should().Be(0);
        sheet.AutoFilter.IsEnabled.Should().BeFalse();
    }
}
