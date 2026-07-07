using ClosedXML.Excel;

namespace FluentExcel.Fluent;

/// <summary>
/// Builds one row of a worksheet. Each <c>Cell(...)</c> call writes the next value in the row
/// (left to right, starting at column 1) and returns a <see cref="CellBuilder"/> for styling.
/// </summary>
public sealed class RowBuilder
{
    private readonly IXLWorksheet _worksheet;
    private readonly int _rowNumber;
    private int _columnNumber = 1;

    internal RowBuilder(IXLWorksheet worksheet, int rowNumber)
    {
        _worksheet = worksheet;
        _rowNumber = rowNumber;
    }

    /// <summary>Writes a string value to the next cell.</summary>
    public CellBuilder Cell(string? value) => WriteAndAdvance(value ?? string.Empty);

    /// <summary>Writes a numeric value to the next cell.</summary>
    public CellBuilder Cell(double value) => WriteAndAdvance(value);

    /// <summary>Writes a numeric value to the next cell.</summary>
    public CellBuilder Cell(int value) => WriteAndAdvance(value);

    /// <summary>Writes a numeric value to the next cell.</summary>
    public CellBuilder Cell(decimal value) => WriteAndAdvance(value);

    /// <summary>Writes a boolean value to the next cell.</summary>
    public CellBuilder Cell(bool value) => WriteAndAdvance(value);

    /// <summary>Writes a date/time value to the next cell.</summary>
    public CellBuilder Cell(DateTime value) => WriteAndAdvance(value);

    /// <summary>
    /// Writes a value of any other type to the next cell (converted via
    /// <see cref="CellValueConverter.ToCellValue"/>; falls back to <c>ToString()</c> for
    /// unsupported types). A <c>null</c> value produces a blank cell.
    /// </summary>
    public CellBuilder Cell(object? value) => WriteAndAdvance(CellValueConverter.ToCellValue(value));

    /// <summary>Leaves the next cell blank and advances the column cursor.</summary>
    public CellBuilder SkipCell() => WriteAndAdvance(Blank.Value);

    /// <summary>Sets the height of this row, in points.</summary>
    public RowBuilder Height(double points)
    {
        _worksheet.Row(_rowNumber).Height = points;
        return this;
    }

    private CellBuilder WriteAndAdvance(XLCellValue value)
    {
        var cell = _worksheet.Cell(_rowNumber, _columnNumber);
        cell.Value = value;
        _columnNumber++;
        return new CellBuilder(cell);
    }
}
