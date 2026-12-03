/// <summary>
/// A number too wide for its cell. Excel never runs a number on over its neighbours as it does text:
/// it shortens a General number to the first of its shorter forms that fits, and otherwise fills the
/// cell with as many <c>#</c> as its width holds.
///
/// The expectations are Excel's own, read over COM (<c>Range.Text</c>) under a Calibri 11 body and cell,
/// the width being the column's width in characters as Excel's ribbon gives it.
/// </summary>
class NumberOverflowTests
{
    [Test]
    // Any code but General: the text, or #
    [Arguments("0", 12345678d, 8.43, "12345678")]
    [Arguments("0", 12345678d, 7, "#######")]
    [Arguments("0", 1234567d, 7, "1234567")]
    [Arguments("0", -1234567d, 7, "#######")]
    [Arguments("#,##0", 1234567d, 8.43, "1,234,567")]
    [Arguments("#,##0", 12345678d, 8.43, "########")]
    [Arguments("0.00%", 0.5, 6, "50.00%")]
    [Arguments("0.00%", 0.5, 5, "#####")]
    [Arguments("yyyy-mm-dd", 45000d, 8.43, "########")]
    [Arguments("yyyy-mm-dd", 45000d, 10, "2023-03-15")]
    // General drops decimals, then turns scientific, and only then fills with #
    [Arguments("General", 1234.56789, 7, "1234.57")]
    [Arguments("General", 1234.56789, 4, "1235")]
    [Arguments("General", 1234.56789, 3, "###")]
    [Arguments("General", -1234.56789, 10, "-1234.5679")]
    [Arguments("General", 3.14159265358979, 10, "3.14159265")]
    [Arguments("General", 0.5, 1, "1")]
    [Arguments("General", 1234567.8, 7, "1234568")]
    [Arguments("General", 99999.9999, 6, "100000")]
    [Arguments("General", 99999.9999, 5, "1E+05")]
    [Arguments("General", 12345678d, 8.43, "12345678")]
    [Arguments("General", 12345678d, 7, "1.2E+07")]
    [Arguments("General", 12345678d, 5, "1E+07")]
    [Arguments("General", 12345678d, 4, "####")]
    [Arguments("General", 123456789012d, 10, "1.2346E+11")]
    // A small number already scientific ends as 0 rather than #
    [Arguments("General", 0.000012345, 7, "1.2E-05")]
    [Arguments("General", 0.000012345, 5, "1E-05")]
    [Arguments("General", 0.000012345, 4, "0")]
    public async Task IsShownAsExcelShowsIt(string formatCode, double value, double characters, string expected)
    {
        // A width of n characters is stored with Calibri 11's padding, 7 of its 9px screen digits
        using var stream = ExcelDateSystemTests.Workbook(
            false,
            (characters * 9 + 7) / 9,
            formatCode,
            ExcelDateSystemTests.DateCell("A1", value.ToString("R", CultureInfo.InvariantCulture), null));

        await Assert.That(ExcelDateSystemTests.CellTexts(stream).Single()).IsEqualTo(expected);
    }
}
