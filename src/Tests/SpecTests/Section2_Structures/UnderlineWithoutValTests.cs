using DocumentFormat.OpenXml.Packaging;

/// <summary>
/// A <c>w:u</c> without <c>w:val</c> declares no underline. Word and LibreOffice draw no line for
/// <c>&lt;w:u w:color="000000"/&gt;</c>, on a style or on a run: the element only carries a colour.
/// Seen in the wild on a Normal style, where it underlined every paragraph of the document.
/// <para>
/// Word resolves <c>w:val</c> and <c>w:color</c> apart, each from the nearest rung that declares it, so
/// a colour-only <c>w:u</c> recolours a line a style draws and <c>w:val="none"</c> takes it off. Probed
/// over COM (Word 16, 2026-12-02), reading <c>Font.Underline</c> and <c>Font.UnderlineColor</c> of each
/// case below.
/// </para>
/// </summary>
public class UnderlineWithoutValTests
{
    const string wNs = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";
    const string text = "Underline";

    static RunProperties Parse(string styles, string rPr = "", string? paragraphStyle = null)
    {
        var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, DocumentFormat.OpenXml.WordprocessingDocumentType.Document))
        {
            var main = document.AddMainDocumentPart();
            var runProperties = rPr == "" ? "" : $"<w:rPr>{rPr}</w:rPr>";
            var paragraphProperties = paragraphStyle == null ? "" : $"""<w:pPr><w:pStyle w:val="{paragraphStyle}"/></w:pPr>""";
            main.Document = [with($"<w:document {wNs}><w:body><w:p>{paragraphProperties}<w:r>{runProperties}<w:t>{text}</w:t></w:r></w:p></w:body></w:document>")];
            main.AddNewPart<StyleDefinitionsPart>().Styles = [with($"<w:styles {wNs}>{styles}</w:styles>")];
        }

        stream.Position = 0;
        var paragraph = (ParagraphElement) new DocumentParser().Parse(stream).Elements[0];
        return paragraph.Runs.Single(_ => _.Text == text).Properties;
    }

    static string Normal(string rPr = "") =>
        $"""<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:rPr>{rPr}</w:rPr></w:style>""";

    static string Derived(string styleId, string rPr) =>
        $"""<w:style w:type="paragraph" w:styleId="{styleId}"><w:name w:val="{styleId}"/><w:basedOn w:val="Normal"/><w:rPr>{rPr}</w:rPr></w:style>""";

    static string Character(string styleId, string rPr) =>
        $"""<w:style w:type="character" w:styleId="{styleId}"><w:name w:val="{styleId}"/><w:rPr>{rPr}</w:rPr></w:style>""";

    const string single = """<w:u w:val="single"/>""";

    [Test]
    public async Task A_style_with_only_a_colour_does_not_underline() =>
        await Assert.That(Parse(Normal("""<w:u w:color="000000"/>""")).Underline).IsFalse();

    [Test]
    public async Task A_run_with_only_a_colour_does_not_underline() =>
        await Assert.That(Parse(Normal(), """<w:u w:color="000000"/>""").Underline).IsFalse();

    [Test]
    public async Task A_style_with_a_value_and_a_colour_still_underlines() =>
        await Assert.That(Parse(Normal("""<w:u w:val="single" w:color="000000"/>""")).Underline).IsTrue();

    // Word: case1, Underline=single, red.
    [Test]
    public async Task A_run_with_only_a_colour_recolours_its_styles_line()
    {
        var properties = Parse(Normal(single), """<w:u w:color="FF0000"/>""");
        await Assert.That(properties.Underline).IsTrue();
        await Assert.That(properties.UnderlineColorHex).IsEqualTo("FF0000");
    }

    // Word: case2, Underline=double (the character style's), red.
    [Test]
    public async Task A_run_with_only_a_colour_keeps_its_character_styles_line()
    {
        var properties = Parse(
            Normal() + Character("CharUnder", """<w:u w:val="double"/>"""),
            """<w:rStyle w:val="CharUnder"/><w:u w:color="FF0000"/>""");
        await Assert.That(properties.Underline).IsTrue();
        await Assert.That(properties.UnderlineStyle).IsEqualTo(UnderlineStyle.Double);
        await Assert.That(properties.UnderlineColorHex).IsEqualTo("FF0000");
    }

    // Word: case3, Underline=single (the paragraph style's), blue.
    [Test]
    public async Task A_character_style_with_only_a_colour_recolours_the_paragraphs_line()
    {
        var properties = Parse(
            Normal(single) + Character("CharColourOnly", """<w:u w:color="0000FF"/>"""),
            """<w:rStyle w:val="CharColourOnly"/>""");
        await Assert.That(properties.Underline).IsTrue();
        await Assert.That(properties.UnderlineColorHex).IsEqualTo("0000FF");
    }

    // Word: case4, Underline=none.
    [Test]
    public async Task A_run_with_none_takes_its_styles_line_off() =>
        await Assert.That(Parse(Normal(single), """<w:u w:val="none"/>""").Underline).IsFalse();

    // Word: case5, Underline=none.
    [Test]
    public async Task A_style_with_none_takes_its_bases_line_off() =>
        await Assert.That(Parse(Normal(single) + Derived("UnderNone", """<w:u w:val="none"/>"""), paragraphStyle: "UnderNone").Underline).IsFalse();

    // Word: case6, Underline=single (the base's), green.
    [Test]
    public async Task A_style_with_only_a_colour_recolours_its_bases_line()
    {
        var properties = Parse(Normal(single) + Derived("UnderColourOnly", """<w:u w:color="00FF00"/>"""), paragraphStyle: "UnderColourOnly");
        await Assert.That(properties.Underline).IsTrue();
        await Assert.That(properties.UnderlineColorHex).IsEqualTo("00FF00");
    }

    [Test]
    public async Task A_run_with_auto_takes_its_styles_colour_off() =>
        await Assert.That(Parse(Normal("""<w:u w:val="single" w:color="00FF00"/>"""), """<w:u w:color="auto"/>""").UnderlineColorHex).IsNull();
}
