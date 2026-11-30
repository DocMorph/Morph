/// <summary>
/// The digit Excel sizes columns by: the widest of 0-9 in the workbook's body font, in whole pixels, as
/// GDI gives it at a device's ppem. That is the advance rounded, except on a face whose hinting or
/// bitmaps move its digits, for which <c>ExcelDigits.txt</c> holds GDI's own: Calibri's are 7px at 15ppem
/// (9pt on a 120-dpi screen), where 7.60 rounds to 8.
///
/// <para>Probed 2026-11-30 over COM (Excel 16, a 120-dpi screen, Microsoft Print to PDF): the pixels a
/// column gains per character, at 6 to 36pt in half points. From 12ppem (7pt) GDI's default width is
/// Excel's digit in all 4956 readings of the 84 families installed, where the rounded advance misses 64
/// and ClearType's natural width (<see cref="NaturalWidths"/>, what Word draws by) misses more. Under
/// 12ppem Excel does not measure the font at all: its digit is the same under every family. The
/// printer's is GDI's as well, in 215 of 216 printed columns, 126 of them where the rules disagree;
/// the one that is not (Tenorite 25.5) the table has as printed.</para>
/// </summary>
static class ExcelDigits
{
    // Excel's screen digit under 12ppem, by ppem, whatever the body font: 6.5pt is 11ppem, and 6px
    static readonly int[] small = [2, 2, 2, 2, 3, 3, 3, 4, 5, 5, 6, 6];

    static readonly Lazy<Dictionary<string, (double Ems, Dictionary<int, int> Pixels)>> table = new(Load);

    /// <summary>The digit on Excel's screen, for a face whose widest digit advances <paramref name="ems"/>.</summary>
    public static int Screen(string family, double ems, int ppem)
    {
        if (ppem < small.Length)
        {
            return small[Math.Max(0, ppem)];
        }

        return Printer(family, ems, ppem);
    }

    /// <summary>The digit on Excel's printer, for a face whose widest digit advances <paramref name="ems"/>.</summary>
    public static int Printer(string family, double ems, int ppem)
    {
        // The table's face has to be the one resolved: a substitute, or another file of the same name
        // (the bundled Karla is not the one Office installs), has an advance of its own and is rounded
        if (table.Value.TryGetValue(family, out var face) &&
            Math.Abs(face.Ems - ems) < 1e-4 &&
            face.Pixels.TryGetValue(ppem, out var pixels))
        {
            return pixels;
        }

        return Math.Max(1, (int) Math.Round(ems * ppem, MidpointRounding.AwayFromZero));
    }

    static Dictionary<string, (double Ems, Dictionary<int, int> Pixels)> Load()
    {
        var result = new Dictionary<string, (double, Dictionary<int, int>)>(StringComparer.OrdinalIgnoreCase);
        foreach (var fields in ExcelStandardHeights.Lines("ExcelDigits.txt"))
        {
            var pixels = fields[3]
                .Split(' ')
                .Select(_ => _.Split(':'))
                .ToDictionary(_ => Number(_[0]), _ => Number(_[1]));
            result[fields[0]] = ((double) Number(fields[1]) / Number(fields[2]), pixels);
        }

        return result;
    }

    static int Number(string text) => int.Parse(text, CultureInfo.InvariantCulture);
}
