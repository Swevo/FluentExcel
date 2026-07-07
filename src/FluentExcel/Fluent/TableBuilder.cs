namespace FluentExcel.Fluent;

/// <summary>
/// Declares the columns of a <c>SheetBuilder.Table(...)</c> call. Each <see cref="Column"/> adds
/// a header cell and a per-row value selector.
/// </summary>
public sealed class TableBuilder<T>
{
    private readonly List<(string Header, Func<T, object?> Selector)> _columns = [];

    internal bool AutoFilterEnabled { get; private set; } = true;
    internal bool FreezeHeaderEnabled { get; private set; } = true;
    internal IReadOnlyList<(string Header, Func<T, object?> Selector)> Columns => _columns;

    /// <summary>Adds a column with a header label and a value selector evaluated per row.</summary>
    public TableBuilder<T> Column(string header, Func<T, object?> selector)
    {
        _columns.Add((header, selector));
        return this;
    }

    /// <summary>Disables the auto-filter dropdown that's added to the header row by default.</summary>
    public TableBuilder<T> NoAutoFilter()
    {
        AutoFilterEnabled = false;
        return this;
    }

    /// <summary>Disables freezing the header row that's enabled by default.</summary>
    public TableBuilder<T> NoFreezeHeader()
    {
        FreezeHeaderEnabled = false;
        return this;
    }
}
