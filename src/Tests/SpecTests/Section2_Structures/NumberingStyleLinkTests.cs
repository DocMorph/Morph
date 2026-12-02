using DocumentFormat.OpenXml.Packaging;

/// <summary>
/// An <c>w:abstractNum</c> that only carries <c>w:numStyleLink</c> has no levels of its own: the named
/// numbering style (<c>w:style w:type="numbering"</c>) points through its <c>w:numPr/w:numId</c> at the
/// abstractNum that holds them (marked with <c>w:styleLink</c>). Word and LibreOffice number such a list
/// with those levels. Seen in the wild on every list of a contract whose list styles were imported
/// ("Geïmporteerde stijl"): no label and no hanging indent was drawn.
/// </summary>
public class NumberingStyleLinkTests
{
    const string wNs = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";

    const string styles =
        """
        <w:style w:type="numbering" w:customStyle="1" w:styleId="ImportedStyle"><w:name w:val="Imported Style"/><w:pPr><w:numPr><w:numId w:val="1"/></w:numPr></w:pPr></w:style>
        """;

    const string linkedLevels =
        """
        <w:abstractNum w:abstractNumId="0"><w:styleLink w:val="ImportedStyle"/>
        <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="upperLetter"/><w:lvlText w:val="%1."/><w:pPr><w:ind w:left="567" w:hanging="567"/></w:pPr></w:lvl></w:abstractNum>
        """;

    const string numbering =
        linkedLevels +
        """
        <w:abstractNum w:abstractNumId="1"><w:numStyleLink w:val="ImportedStyle"/></w:abstractNum>
        <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
        <w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>
        """;

    static List<ParagraphElement> Parse(string numberingXml, int numId = 2)
    {
        var item = $"<w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"{numId}\"/></w:numPr></w:pPr><w:r><w:t>Item</w:t></w:r></w:p>";
        var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, DocumentFormat.OpenXml.WordprocessingDocumentType.Document))
        {
            var main = document.AddMainDocumentPart();
            main.Document = [with($"<w:document {wNs}><w:body>{item}{item}</w:body></w:document>")];
            main.AddNewPart<StyleDefinitionsPart>().Styles = [with($"<w:styles {wNs}>{styles}</w:styles>")];
            main.AddNewPart<NumberingDefinitionsPart>().Numbering = [with($"<w:numbering {wNs}>{numberingXml}</w:numbering>")];
        }

        stream.Position = 0;
        return new DocumentParser().Parse(stream).Elements.Paragraphs().ToList();
    }

    [Test]
    public async Task A_list_linked_to_a_numbering_style_takes_the_linked_labels()
    {
        var paragraphs = Parse(numbering);

        await Assert.That(paragraphs.Select(_ => _.Properties.Numbering?.Text ?? "")).IsEquivalentTo(["A.", "B."]);
    }

    [Test]
    public async Task A_list_linked_to_a_numbering_style_takes_the_linked_indent()
    {
        var paragraph = Parse(numbering)[0];

        await Assert.That(paragraph.Properties.LeftIndentPoints).IsEqualTo(28.35).Within(0.01);
        await Assert.That(paragraph.Properties.HangingIndentPoints).IsEqualTo(28.35).Within(0.01);
    }

    [Test]
    public async Task A_link_to_a_style_that_does_not_exist_stays_unnumbered()
    {
        var dangling =
            """
            <w:abstractNum w:abstractNumId="1"><w:numStyleLink w:val="MissingStyle"/></w:abstractNum>
            <w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>
            """;

        var paragraphs = Parse(dangling);

        await Assert.That(paragraphs.All(_ => _.Properties.Numbering == null)).IsTrue();
    }
}
