using ClosedXML.Excel;

namespace FluentExcel.Fluent;

/// <summary>
/// Fluent styling for a single cell. Returned by <see cref="RowBuilder"/>'s <c>Cell(...)</c>
/// overloads; chain style calls on the result (e.g. <c>row.Cell("Total").Bold().AlignRight()</c>).
/// </summary>
public sealed class CellBuilder
{
    private readonly IXLCell _cell;

    internal CellBuilder(IXLCell cell) => _cell = cell;

    /// <summary>Sets or clears bold.</summary>
    public CellBuilder Bold(bool value = true)
    {
        _cell.Style.Font.Bold = value;
        return this;
    }

    /// <summary>Sets or clears italic.</summary>
    public CellBuilder Italic(bool value = true)
    {
        _cell.Style.Font.Italic = value;
        return this;
    }

    /// <summary>Sets the font size in points.</summary>
    public CellBuilder FontSize(double size)
    {
        _cell.Style.Font.FontSize = size;
        return this;
    }

    /// <summary>Sets the font (text) color, e.g. <c>"#FF0000"</c>.</summary>
    public CellBuilder Color(string color)
    {
        _cell.Style.Font.FontColor = ColorHelper.Parse(color);
        return this;
    }

    /// <summary>Fills the cell background, e.g. <c>"#FFF2CC"</c>.</summary>
    public CellBuilder Background(string color)
    {
        _cell.Style.Fill.BackgroundColor = ColorHelper.Parse(color);
        return this;
    }

    /// <summary>
    /// Sets an Excel number format string, e.g. <c>"#,##0.00"</c>, <c>"0.00%"</c>,
    /// <c>"yyyy-mm-dd"</c>, or <c>"$#,##0.00"</c>.
    /// </summary>
    public CellBuilder NumberFormat(string format)
    {
        _cell.Style.NumberFormat.Format = format;
        return this;
    }

    /// <summary>Left-aligns the cell content (the default).</summary>
    public CellBuilder AlignLeft() => Align(XLAlignmentHorizontalValues.Left);

    /// <summary>Center-aligns the cell content.</summary>
    public CellBuilder AlignCenter() => Align(XLAlignmentHorizontalValues.Center);

    /// <summary>Right-aligns the cell content.</summary>
    public CellBuilder AlignRight() => Align(XLAlignmentHorizontalValues.Right);

    /// <summary>Draws a border around the cell.</summary>
    public CellBuilder Border(XLBorderStyleValues style = XLBorderStyleValues.Thin)
    {
        _cell.Style.Border.OutsideBorder = style;
        return this;
    }

    /// <summary>Wraps text within the cell instead of overflowing into neighboring cells.</summary>
    public CellBuilder WrapText(bool value = true)
    {
        _cell.Style.Alignment.WrapText = value;
        return this;
    }

    private CellBuilder Align(XLAlignmentHorizontalValues value)
    {
        _cell.Style.Alignment.Horizontal = value;
        return this;
    }
}
