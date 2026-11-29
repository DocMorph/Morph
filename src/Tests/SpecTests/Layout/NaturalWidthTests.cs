/// <summary>
/// Word draws a glyph in compatibility mode 15 at the hinted width GDI gives for ClearType natural
/// quality (<see cref="NaturalWidths"/>), read off its XPS on 2026-11-29: at 17ppem (10pt) Century
/// Gothic's i draws 4px and its v 10, though their linear advances (3.40 and 9.42px) round to 3 and
/// 9, while its t draws the 6 its 5.76 rounds to. The table holds only those differences, keyed by
/// the font file's checksum.
/// </summary>
public class NaturalWidthTests
{
    static FontMetrics Face(string file) =>
        FontMetricsReader.Read(Path.Combine(ProjectFiles.ProjectDirectory, "..", "Fonts", file))!;

    [Test]
    [Arguments('i', 1)]
    [Arguments('v', 1)]
    [Arguments('t', 0)]
    [Arguments('l', 0)]
    public async Task CenturyGothic_DrawsItsHintedWidths(char character, int pixels)
    {
        var widths = Face("Century_Gothic_400.ttf").NaturalWidths;

        await Assert.That(widths).IsNotNull();
        await Assert.That(widths!.Adjustment(17, character)).IsEqualTo(pixels);
    }

    // A face with no gasp table is never grid fitted, and the corpus references lay it out on its
    // rounded advances: business-plans/05's Baskerville Old Face has no entry
    [Test]
    public async Task FaceWithoutGasp_HasNoTable() =>
        await Assert.That(Face("Baskerville_Old_Face_400.ttf").NaturalWidths).IsNull();
}
