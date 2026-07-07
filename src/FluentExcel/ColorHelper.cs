using ClosedXML.Excel;

namespace FluentExcel;

/// <summary>Parses a hex color string (e.g. "#FF0000", "FF0000", or 8-digit ARGB) into an <see cref="XLColor"/>.</summary>
internal static class ColorHelper
{
    public static XLColor Parse(string value)
    {
        ArgumentNullException.ThrowIfNull(value);
        var trimmed = value.Trim();

        try
        {
            return XLColor.FromHtml(trimmed);
        }
        catch (Exception ex)
        {
            throw new FormatException(
                $"Unrecognized color '{value}'. Use a hex value, e.g. \"#FF0000\" (RGB) or \"#FFFF0000\" (ARGB).", ex);
        }
    }
}
