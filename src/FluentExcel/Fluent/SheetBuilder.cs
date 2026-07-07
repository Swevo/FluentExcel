using ClosedXML.Excel;

namespace FluentExcel.Fluent;

/// <summary>
/// Builds one worksheet's content. Rows are appended sequentially starting at row 1; call
/// <see cref="Row"/> for hand-built rows or <see cref="Table{T}"/> for a header + data-rows
/// block built from an <see cref="IEnumerable{T}"/>.
/// </summary>
public sealed class SheetBuilder
{
    private readonly IXLWorksheet _worksheet;
    private int _currentRowNumber;

    internal SheetBuilder(IXLWorksheet worksheet) => _worksheet = worksheet;

    /// <summary>Appends one row and returns its 1-based row number.</summary>
    public int Row(Action<RowBuilder> build)
    {
        _currentRowNumber++;
        var row = new RowBuilder(_worksheet, _currentRowNumber);
        build(row);
        return _currentRowNumber;
    }

    /// <summary>Advances past a blank row without writing anything.</summary>
    public SheetBuilder EmptyRow()
    {
        _currentRowNumber++;
        return this;
    }

    /// <summary>
    /// Appends a bold header row followed by one data row per item in <paramref name="items"/>.
    /// By default freezes the header row and adds an auto-filter — disable either via
    /// <see cref="TableBuilder{T}.NoFreezeHeader"/> / <see cref="TableBuilder{T}.NoAutoFilter"/>.
    /// </summary>
    public SheetBuilder Table<T>(IEnumerable<T> items, Action<TableBuilder<T>> configure)
    {
        var builder = new TableBuilder<T>();
        configure(builder);

        if (builder.Columns.Count == 0)
            throw new InvalidOperationException("Table(...) requires at least one Column(...) call.");

        var headerRowNumber = Row(row =>
        {
            foreach (var (header, _) in builder.Columns)
                row.Cell(header).Bold();
        });

        var lastRowNumber = headerRowNumber;
        foreach (var item in items)
        {
            lastRowNumber = Row(row =>
            {
                foreach (var (_, selector) in builder.Columns)
                    row.Cell(selector(item));
            });
        }

        if (builder.FreezeHeaderEnabled)
            _worksheet.SheetView.FreezeRows(headerRowNumber);

        if (builder.AutoFilterEnabled)
            _worksheet.Range(headerRowNumber, 1, lastRowNumber, builder.Columns.Count).SetAutoFilter();

        return this;
    }

    /// <summary>Freezes the first row so it stays visible while scrolling.</summary>
    public SheetBuilder FreezeTopRow()
    {
        _worksheet.SheetView.FreezeRows(1);
        return this;
    }

    /// <summary>Sets the width of a 1-based column.</summary>
    public SheetBuilder ColumnWidth(int columnNumber, double width)
    {
        _worksheet.Column(columnNumber).Width = width;
        return this;
    }

    /// <summary>Auto-sizes every column that has content to fit it.</summary>
    public SheetBuilder AutoFitColumns()
    {
        _worksheet.Columns().AdjustToContents();
        return this;
    }
}
