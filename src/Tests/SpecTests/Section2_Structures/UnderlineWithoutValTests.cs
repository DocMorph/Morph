using DocumentFormat.OpenXml.Packaging;

/// <summary>
/// A <c>w:u</c> without <c>w:val</c> declares no underline. Word and LibreOffice draw no line for
/// <c>&lt;w:u w:color="000000"/&gt;</c>, on a style or on a run: the element only carries a colour.
/// Seen in the wild on a Normal style, where it underlined every paragraph of the document.
/// </summary>
public class UnderlineWithoutValTests
{
    const string wNs = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";
    const string text = "Underline";

    static RunProperties Parse(string styles, string rPr = "")
    {
        var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, DocumentFormat.OpenXml.WordprocessingDocumentType.Document))
        {
            var main = document.AddMainDocumentPart();
            var runProperties = rPr == "" ? "" : $"<w:rPr>{rPr}</w:rPr>";
            main.Document = [with($"<w:document {wNs}><w:body><w:p><w:r>{runProperties}<w:t>{text}</w:t></w:r></w:p></w:body></w:document>")];
            main.AddNewPart<StyleDefinitionsPart>().Styles = [with($"<w:styles {wNs}>{styles}</w:styles>")];
        }

        stream.Position = 0;
        var paragraph = (ParagraphElement) new DocumentParser().Parse(stream).Elements[0];
        return paragraph.Runs.Single(_ => _.Text == text).Properties;
    }

    static string Normal(string rPr = "") =>
        $"""<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:rPr>{rPr}</w:rPr></w:style>""";

    [Test]
    public async Task A_style_with_only_a_colour_does_not_underline() =>
        await Assert.That(Parse(Normal("""<w:u w:color="000000"/>""")).Underline).IsFalse();

    [Test]
    public async Task A_run_with_only_a_colour_does_not_underline() =>
        await Assert.That(Parse(Normal(), """<w:u w:color="000000"/>""").Underline).IsFalse();

    [Test]
    public async Task A_style_with_a_value_and_a_colour_still_underlines() =>
        await Assert.That(Parse(Normal("""<w:u w:val="single" w:color="000000"/>""")).Underline).IsTrue();
}
