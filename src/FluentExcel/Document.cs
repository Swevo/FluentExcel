using ClosedXML.Excel;
using FluentExcel.Fluent;

namespace FluentExcel;

/// <summary>
/// Entry point for building an Excel workbook with FluentExcel's fluent API. Built on top of
/// <a href="https://github.com/ClosedXML/ClosedXML">ClosedXML</a> (MIT-licensed).
/// </summary>
/// <example>
/// <code>
/// Document.Create(workbook =>
/// {
///     workbook.Sheet("Orders", sheet =>
///     {
///         sheet.Row(row =>
///         {
///             row.Cell("Order").Bold();
///             row.Cell("Total").Bold();
///         });
///         sheet.Row(row =>
///         {
///             row.Cell("A1001");
///             row.Cell(42.50).NumberFormat("$#,##0.00");
///         });
///         sheet.AutoFitColumns();
///     });
/// }).SaveAs("orders.xlsx");
/// </code>
/// </example>
public sealed class Document : IDisposable
{
    private readonly XLWorkbook _workbook;

    private Document(XLWorkbook workbook) => _workbook = workbook;

    /// <summary>Creates a workbook from a builder callback. Requires at least one <c>Sheet(...)</c>.</summary>
    public static Document Create(Action<WorkbookBuilder> build)
    {
        var builder = new WorkbookBuilder();
        build(builder);

        if (builder.Workbook.Worksheets.Count == 0)
        {
            builder.Workbook.Dispose();
            throw new InvalidOperationException("Document requires at least one Sheet(...) call.");
        }

        return new Document(builder.Workbook);
    }

    /// <summary>Saves the workbook to the given file path.</summary>
    public void SaveAs(string path) => _workbook.SaveAs(path);

    /// <summary>Serializes the workbook to a byte array (an in-memory .xlsx file).</summary>
    public byte[] ToByteArray()
    {
        using var stream = new MemoryStream();
        _workbook.SaveAs(stream);
        return stream.ToArray();
    }

    /// <inheritdoc />
    public void Dispose() => _workbook.Dispose();
}
