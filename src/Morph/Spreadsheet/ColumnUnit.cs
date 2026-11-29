/// <summary>
/// Excel's column-width unit as it holds and prints a column: the workbook's body font's widest digit
/// in whole pixels of its 120-dpi screen and of its 600-dpi printer. Probed over COM and Excel's XPS
/// (2026-11-29, a 120-dpi screen, Microsoft Print to PDF at A4):
/// <list type="bullet">
/// <item>Each digit is the max digit's advance at that device's whole ppem, rounded: 9 and 47px under
/// a Calibri 11 body, 10 and 50 under Segoe UI 11, 10 and 51 under Century Gothic 11, 11 and 56 under
/// Georgia 11, 9 and 46 under Arial 10.</item>
/// <item>Excel holds a column in whole screen pixels, a stored width of <c>w</c> characters being
/// ECMA-376's <c>Truncate(((256w + Truncate(128 / digit)) / 256) × digit)</c> (<c>Columns.Width</c>
/// reads back that many 0.6pt pixels; 14.625 characters of Segoe UI 11 is 146px, 67.75 of Arial 11
/// 677).</item>
/// <item>It prints those pixels at <c>round(pixels ÷ screen digit × printer digit)</c> printer pixels,
/// then scales them by the zoom: Calibri 11's 16, 21 and 25px columns print 84, 110 and 131px, and
/// simple-blue-timesheet-invoice's 146px column 730 (650 at its 89%).</item>
/// </list>
/// The unrounded advance (<c>SheetGridBuilder.MaxDigitWidth</c>) had run Segoe UI's printed columns 1.2%
/// narrow and Calibri's 1.1% wide; the rounding gives every unit fitted to printed gridlines before the
/// rule was known (7.519 for Calibri 11, 7.685 Corbel, 8.167 Consolas, in 96-dpi pixels).
/// </summary>
readonly record struct ColumnUnit(int ScreenPixels, int PrinterPixels)
{
    const int screenDpi = 120;
    const int printerDpi = 600;

    /// <summary>A stored width of <paramref name="characters"/> as printed at 100%, in points.</summary>
    public double Points(double characters)
    {
        if (characters <= 0)
        {
            return 0;
        }

        return PrinterPixelsOf(characters) * 72.0 / printerDpi;
    }

    /// <summary>A stored width of <paramref name="characters"/> in whole 600-dpi printer pixels, at 100%.</summary>
    public long PrinterPixelsOf(double characters)
    {
        if (characters <= 0)
        {
            return 0;
        }

        // ECMA-376 §18.3.1.13's pixels: Truncate(((256 × width + Truncate(128 / digit)) / 256) × digit),
        // which holds business-plan-checklist's 67.75 characters of Arial 11 at 677px, not 678
        var screen = Math.Truncate((256 * characters + Math.Truncate(128.0 / ScreenPixels)) / 256 * ScreenPixels);
        return (long) Math.Round(screen / ScreenPixels * PrinterPixels, MidpointRounding.AwayFromZero);
    }

    /// <summary>The unit of a body font: its widest digit's advance in ems at each device's whole ppem, rounded.</summary>
    public static ColumnUnit Of(Func<string, bool, bool, FontMetrics?> resolveFont, string family, double sizePoints)
    {
        // the max digit's advance in ems, from its 96-dpi width (which falls back to Calibri 11's)
        var ems = SheetGridBuilder.MaxDigitWidth(resolveFont, family, sizePoints) * 72 / 96 / sizePoints;
        return new(Device(ems, sizePoints, screenDpi), Device(ems, sizePoints, printerDpi));
    }

    static int Device(double ems, double sizePoints, int dpi)
    {
        var ppem = Math.Round(sizePoints * dpi / 72, MidpointRounding.AwayFromZero);
        return Math.Max(1, (int) Math.Round(ems * ppem, MidpointRounding.AwayFromZero));
    }
}
