using ClosedXML.Excel;

namespace FluentExcel;

/// <summary>
/// Converts a loosely-typed value (as passed from a <c>Table</c> column selector or a plain
/// <c>object?</c> cell call) into an <see cref="XLCellValue"/>. Falls back to
/// <see cref="object.ToString"/> for unsupported types rather than throwing, since report data
/// often includes enums, custom value types, or nullable wrappers.
/// </summary>
internal static class CellValueConverter
{
    public static XLCellValue ToCellValue(object? value) => value switch
    {
        null => Blank.Value,
        XLCellValue cellValue => cellValue,
        string s => s,
        bool b => b,
        DateTime dt => dt,
        DateTimeOffset dto => dto.DateTime,
        TimeSpan ts => ts,
        sbyte n => n,
        byte n => n,
        short n => n,
        ushort n => n,
        int n => n,
        uint n => n,
        long n => n,
        ulong n => n,
        float n => n,
        double n => n,
        decimal n => n,
        Enum e => e.ToString(),
        _ => value.ToString() ?? string.Empty,
    };
}
