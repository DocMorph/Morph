/// <summary>
/// Spec tests for the ECMA-376 number-format engine.
///
/// The expectations are Excel's own output, and the cases are drawn from the format codes the
/// spreadsheet corpus actually contains — currency, accounting, dates, percent and the conditional
/// phone-number pattern — plus the language features those rest on. This runs without any rendering,
/// which is why it is the first thing built: a wrong number here is invisible in a page comparison,
/// showing up only as slightly-wrong text inside an otherwise correct-looking grid.
/// </summary>
public class NumberFormatTests
{
    public static IEnumerable<(string Code, double Value, string Expected)> NumericCases() =>
    [
        // General
        ("General", 1234.5, "1234.5"),
        ("General", 42, "42"),
        ("General", -7, "-7"),

        // General is eleven characters at most, a minus sign aside, however wide the cell: fixed,
        // rounded to the decimals that leaves, or scientific where that shows more of the number.
        ("General", 99999999999, "99999999999"),
        ("General", -99999999999, "-99999999999"),
        ("General", 999999999999, "1E+12"),
        ("General", 123456789012, "1.23457E+11"),
        ("General", 12345678901.5, "12345678902"),
        ("General", 99999999999.9, "1E+11"),
        ("General", 123456.789012345, "123456.789"),
        ("General", -1234.5678901234, "-1234.56789"),
        ("General", 0.12345678901234, "0.123456789"),
        ("General", 0.000123456789, "0.000123457"),
        ("General", 0.000012345, "0.000012345"),
        ("General", 0.00001, "0.00001"),
        ("General", 0.0000001234, "1.234E-07"),
        ("General", 0.30000000000000004, "0.3"),
        ("General", 0.99999999999, "1"),
        ("General", 1e15, "1E+15"),
        ("General", 1.23456789012345e20, "1.23457E+20"),
        ("General", -1.23456789012345e-20, "-1.23457E-20"),
        ("General", 1.5e-100, "1.5E-100"),

        // Builtin shapes
        ("0", 42.6, "43"),
        ("0", -42.6, "-43"),
        ("0.00", 3.14159, "3.14"),
        ("#,##0", 1234567, "1,234,567"),
        ("#,##0.00", 1234.5, "1,234.50"),
        ("0%", 0.42, "42%"),
        ("0.00%", 0.4256, "42.56%"),

        // A '#' before the point drops a lone leading zero; a '0' keeps it.
        ("#.##", 0.5, ".5"),
        ("0.##", 0.5, "0.5"),

        // Zero padding
        ("00000", 42, "00042"),

        // The corpus's dominant currency code, and its bracketed-locale variant.
        ("\"$\"#,##0.00", 1234.5, "$1,234.50"),
        ("\"$\"#,##0.00", -1234.5, "-$1,234.50"),
        ("[$$-409]#,##0.00", 99.9, "$99.90"),

        // Negative section supplies its own parentheses, so no automatic minus is added.
        ("\"$\"#,##0.00_);(\"$\"#,##0.00)", -1234.5, "($1,234.50)"),
        ("\"$\"#,##0.00_);(\"$\"#,##0.00)", 1234.5, "$1,234.50 "),

        // Zero section
        ("0.00;-0.00;\"zero\"", 0, "zero"),

        // An empty section hides the value.
        ("0.00;;", 0, ""),

        // Trailing comma scales by a thousand.
        ("#,##0,", 1234567, "1,235"),

        // The conditional phone-number pattern the corpus uses.
        ("[<=9999999]###\\-####;\\(###\\)\\ ###\\-####", 5551234, "555-1234"),
        ("[<=9999999]###\\-####;\\(###\\)\\ ###\\-####", 2065551234, "(206) 555-1234"),

        // Rounded on the number as it reads to fifteen digits, as Excel rounds: 750 * 1.0875 is the
        // double 815.6249999999999, which Excel shows as $815.63; 1.005 is 1.00499999999999989...
        ("\"$\"#,##0.00", 750 * 1.0875, "$815.63"),
        ("0.00", 1.005, "1.01"),
        ("0.00", 2.675, "2.68"),
        ("0.0", 0.1 + 0.2 + 0.05, "0.4"),
        ("0%", 0.125 * 4 + 0.005, "51%"),
        ("0.00", -1.005, "-1.01"),
        ("#,##0", 1e20, "100,000,000,000,000,000,000")
    ];

    [Test]
    [MethodDataSource(nameof(NumericCases))]
    public async Task Numeric(string code, double value, string expected) =>
        await Assert.That(NumberFormat.Format(value, code, DateSystem.From1900).Text).IsEqualTo(expected);

    public static IEnumerable<(string Code, double Serial, string Expected)> DateCases() =>
    [
        // Serial 44927 is 2023-01-01; 1 is 1900-01-01.
        ("m/d/yyyy", 44927, "1/1/2023"),
        ("mm/dd/yy", 44927, "01/01/23"),
        ("m/d/yy", 45000, "3/15/23"),
        ("d-mmm-yy", 44927, "1-Jan-23"),
        ("mmmm d, yyyy", 44927, "January 1, 2023"),
        ("mmm", 44927, "Jan"),
        ("mmmmm", 44927, "J"),
        ("dddd", 44927, "Sunday"),
        ("ddd", 44927, "Sun"),
        ("m/d/yyyy", 1, "1/1/1900"),

        // 'm' is a minute next to an hour or a second, a month otherwise. 0.5 is noon.
        ("h:mm", 0.5, "12:00"),
        ("hh:mm:ss", 0.5, "12:00:00"),
        ("h:mm AM/PM", 0.5, "12:00 PM"),
        ("h:mm AM/PM", 0.25, "6:00 AM"),

        // Elapsed totals do not wrap: 1.5 days is 36 hours, not 12.
        ("[h]:mm", 1.5, "36:00")
    ];

    [Test]
    [MethodDataSource(nameof(DateCases))]
    public async Task Dates(string code, double serial, string expected) =>
        await Assert.That(NumberFormat.Format(serial, code, DateSystem.From1900).Text).IsEqualTo(expected);

    [Test]
    public async Task RedNegativeCarriesItsColour()
    {
        var negative = NumberFormat.Format(-5, "\"$\"#,##0.00_);[Red](\"$\"#,##0.00)", DateSystem.From1900);
        await Assert.That(negative.ColorHex).IsEqualTo("FF0000");

        var positive = NumberFormat.Format(5, "\"$\"#,##0.00_);[Red](\"$\"#,##0.00)", DateSystem.From1900);
        await Assert.That(positive.ColorHex).IsNull();
    }

    [Test]
    public async Task TextUsesTheFourthSectionOnly()
    {
        const string accounting = "_(* #,##0_);_(* (#,##0);_(* \"-\"_);_(@_)";
        await Assert.That(NumberFormat.FormatText("hello", accounting).Text).IsEqualTo(" hello ");

        // With fewer than four sections a text cell passes through untouched.
        await Assert.That(NumberFormat.FormatText("hello", "#,##0").Text).IsEqualTo("hello");
    }

    [Test]
    public async Task AccountingDashesZeroAndPadsWidth()
    {
        const string accounting = "_(\"$\"* #,##0.00_);_(\"$\"* (#,##0.00);_(\"$\"* \"-\"??_);_(@_)";
        await Assert.That(NumberFormat.Format(0, accounting, DateSystem.From1900).Text).Contains("-");
        await Assert.That(NumberFormat.Format(1234.5, accounting, DateSystem.From1900).Text).Contains("1,234.50");
        await Assert.That(NumberFormat.Format(-1234.5, accounting, DateSystem.From1900).Text).Contains("(1,234.50)");
    }

    [Test]
    [Arguments(14, "m/d/yyyy")]
    [Arguments(9, "0%")]
    [Arguments(44, "_(\"$\"* #,##0.00_);_(\"$\"* (#,##0.00);_(\"$\"* \"-\"??_);_(@_)")]
    [Arguments(49, "@")]
    public async Task BuiltinIdsResolve(int id, string expected) =>
        await Assert.That(BuiltinNumberFormats.Code(id)).IsEqualTo(expected);

    [Test]
    public async Task CustomIdsAreNotBuiltin() =>
        await Assert.That(BuiltinNumberFormats.Code(164)).IsNull();

    // 37377 is 1 May 2002, chart-area's first category. Each culture is given its short-date pattern and
    // separator outright, since ICU and Windows disagree on some (en-AU is d/M/yyyy in one, d/MM/yyyy in
    // the other); an empty pattern is the invariant culture.
    public static IEnumerable<(string Pattern, string Separator, string Code, string Expected)> CultureCases() =>
    [
        // The system short date follows the culture, as Office follows the machine.
        ("", "/", "m/d/yyyy", "5/1/2002"),
        ("M/d/yyyy", "/", "m/d/yyyy", "5/1/2002"),
        ("d/MM/yyyy", "/", "m/d/yyyy", "1/05/2002"),
        ("dd/MM/yyyy", "/", "m/d/yyyy", "01/05/2002"),
        ("dd.MM.yyyy", ".", "m/d/yyyy", "01.05.2002"),
        ("yyyy/MM/dd", "/", "m/d/yyyy", "2002/05/01"),

        // '/' in a pattern stands for the culture's own separator.
        ("dd/MM/yyyy", "-", "m/d/yyyy", "01-05-2002"),

        // Month names and quoted text carry over.
        ("d MMM yyyy", "/", "m/d/yyyy", "1 May 2002"),
        ("yyyy'年'M'月'd'日'", "/", "m/d/yyyy", "2002年5月1日"),

        // Any other code is the document's own, whatever the culture.
        ("d/MM/yyyy", "/", "mm/dd/yyyy", "05/01/2002"),
        ("d/MM/yyyy", "/", "d-mmm-yy", "1-May-02")
    ];

    [Test]
    [MethodDataSource(nameof(CultureCases))]
    public async Task SystemShortDateFollowsTheCulture(string pattern, string separator, string code, string expected)
    {
        var culture = CultureInfo.InvariantCulture;
        if (pattern.Length > 0)
        {
            culture = (CultureInfo) CultureInfo.GetCultureInfo("en-US").Clone();
            culture.DateTimeFormat.ShortDatePattern = pattern;
            culture.DateTimeFormat.DateSeparator = separator;
        }

        await Assert.That(NumberFormat.Format(37377, NumberFormat.Localize(code, culture), DateSystem.From1900).Text).IsEqualTo(expected);
    }
}
