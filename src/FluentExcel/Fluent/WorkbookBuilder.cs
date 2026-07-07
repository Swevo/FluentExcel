using ClosedXML.Excel;

namespace FluentExcel.Fluent;

/// <summary>Top-level workbook builder passed to <c>Document.Create(...)</c>.</summary>
public sealed class WorkbookBuilder
{
    internal readonly XLWorkbook Workbook = new();

    /// <summary>Adds a worksheet with the given name and builds its content.</summary>
    public WorkbookBuilder Sheet(string name, Action<SheetBuilder> build)
    {
        var worksheet = Workbook.Worksheets.Add(name);
        var builder = new SheetBuilder(worksheet);
        build(builder);
        return this;
    }
}
