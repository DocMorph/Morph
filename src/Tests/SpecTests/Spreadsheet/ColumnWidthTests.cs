/// <summary>
/// Spec tests for Excel's column-width unit (ECMA-376 §18.3.1.13), probed at A4 against printed
/// gridlines. Three properties are pinned:
///
/// It is the widest of the digits 0-9, not the '0' — which only shows on a face with proportional
/// figures. Of the six probed, Corbel alone has a digit wider than its zero (7.691 against 7.534),
/// and taking the maximum moves its predicted width from 2.0% wide to 0.1%.
///
/// As PRINTED it is a whole pixel of the 600-dpi printer: the digit's advance at the printer's whole
/// ppem, rounded (2026-11-29, columns printed over COM stepping 47px a character under Calibri 11, 50
/// under Segoe UI 11, 51 under Century Gothic 11, 56 under Georgia 11 and 46 under Arial 10). That
/// gives every unit fitted to printed gridlines earlier — 7.519 for Calibri 11 where its advance is
/// 7.434, an earlier whole-pixel rounding at 96 dpi having cost up to 5.8% — and
/// <see cref="SheetGridBuilder.MaxDigitWidth"/> is the unrounded advance it is rounded from.
/// </summary>
public class ColumnWidthTests
{
    static double Measure(string family, double sizePoints, Func<string, string?>? fontFallback = null)
    {
        var fontDirectory = Path.Combine(ProjectFiles.ProjectDirectory, "..", "Fonts");
        using var resolver = LayoutFonts.CreateResolver(fontDirectory, fontFallback);
        return SheetGridBuilder.MaxDigitWidth(LayoutFonts.ToDelegate(resolver), family, sizePoints);
    }

    [Test]
    public async Task Calibri11_IsTheExactAdvance_NotSeven()
    {
        var unit = Measure("Calibri", 11);

        await Assert.That(unit).IsEqualTo(7.434).Within(0.01);
    }

    [Test]
    public async Task Corbel11_UsesItsWidestDigit_NotTheZero()
    {
        // Corbel's zero advances 7.534px at 11pt; its widest digit 7.691. Excel's measured unit is
        // 7.685, so only the maximum matches.
        var unit = Measure("Corbel", 11);

        await Assert.That(unit).IsGreaterThan(7.6);
        await Assert.That(unit).IsEqualTo(7.691).Within(0.01);
    }

    /// <summary>
    /// The caller's substitution map decides the unit for a family the directory cannot serve — the
    /// grid has to be measured off the face the painter will draw, and the map is what names it.
    ///
    /// Dropping the map is invisible in both the corpus (no scenario supplies one) and the Blazor app
    /// (its map names Aptos, which is also DefaultFont). It shows the moment they differ: without the
    /// map an unresolvable family measures Aptos at 7.835, with it Georgia at 9.002 — a 15% wider
    /// column, on every output format, since the parse is shared.
    /// </summary>
    [Test]
    public async Task SubstitutedFace_IsMeasuredRatherThanTheDefaultFont()
    {
        var substituted = Measure("No Such Face 9000", 11, _ => "Georgia");
        var unsubstituted = Measure("No Such Face 9000", 11);

        await Assert.That(substituted).IsEqualTo(9.002).Within(0.01);
        await Assert.That(unsubstituted).IsEqualTo(7.835).Within(0.01);
    }

    /// <summary>
    /// And only for a family that genuinely misses: a map is a last resort, not an override, so a
    /// face the directory holds is measured as itself. Arial is in the bundled directory at 8.157.
    /// </summary>
    [Test]
    public async Task ResolvableFace_IgnoresTheSubstitutionMap()
    {
        var unit = Measure("Arial", 11, _ => "Georgia");

        await Assert.That(unit).IsEqualTo(8.157).Within(0.01);
    }

    static ColumnUnit Unit(string family, double sizePoints)
    {
        var fontDirectory = Path.Combine(ProjectFiles.ProjectDirectory, "..", "Fonts");
        using var resolver = LayoutFonts.CreateResolver(fontDirectory, null);
        return ColumnUnit.Of(LayoutFonts.ToDelegate(resolver), family, sizePoints);
    }

    // The digit in whole pixels of the 120-dpi screen and the 600-dpi printer: what Excel's columns
    // step by per character on each
    [Test]
    [Arguments("Calibri", 11, 9, 47)]
    [Arguments("Segoe UI", 11, 10, 50)]
    [Arguments("Century Gothic", 11, 10, 51)]
    [Arguments("Georgia", 11, 11, 56)]
    [Arguments("Arial", 10, 9, 46)]
    [Arguments("Corbel", 11, 9, 48)]
    [Arguments("Consolas", 11, 10, 51)]
    public async Task Unit_IsAWholePixelOnEachDevice(string family, double sizePoints, int screenPixels, int printerPixels)
    {
        var unit = Unit(family, sizePoints);

        await Assert.That(unit.ScreenPixels).IsEqualTo(screenPixels);
        await Assert.That(unit.PrinterPixels).IsEqualTo(printerPixels);
    }

    // A stored width is held in whole screen pixels and printed from them: simple-blue-timesheet-invoice's
    // 14.625-character Segoe UI 11 column is 146px on the screen and 730 on the printer, where 14.625
    // printer digits would be 731; Calibri 11's 16 screen pixels (1.777 characters) print 84
    [Test]
    [Arguments("Segoe UI", 14.625, 730)]
    [Arguments("Calibri", 1.77734375, 84)]
    [Arguments("Calibri", 2.77734375, 131)]
    [Arguments("Georgia", 1.6328125, 92)]
    public async Task Column_PrintsItsScreenPixels(string family, double characters, int printerPixels)
    {
        var points = Unit(family, 11).Points(characters);

        await Assert.That(points).IsEqualTo(printerPixels * 72.0 / 600).Within(1e-9);
    }

    [Test]
    public async Task UnresolvableFace_FallsBackToCalibri()
    {
        // The real resolver substitutes a face for any name, so the fallback branch only fires when
        // resolution genuinely fails — modelled here with a delegate that returns nothing.
        var unit = SheetGridBuilder.MaxDigitWidth((_, _, _) => null, "No Such Face 9000", 11);

        await Assert.That(unit).IsEqualTo(7.434);
    }
}
