using DocumentFormat.OpenXml.Packaging;

/// <summary>
/// A page or column break that shares a run with text: the break closes the paragraph on the text before
/// it and the text after it opens the next, rather than taking the run's text with it. python-docx writes
/// <c>&lt;w:t&gt;End.&lt;/w:t&gt;&lt;w:br w:type="page"/&gt;</c> as one run. And the runs of a tracked change are
/// read as any run is, so a break or a line break inside one is not lost.
/// </summary>
public class BreakInRunTests
{
    const string wNs = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";

    static IReadOnlyList<DocumentElement> Parse(string body)
    {
        var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, DocumentFormat.OpenXml.WordprocessingDocumentType.Document))
        {
            var main = document.AddMainDocumentPart();
            main.Document = [with($"<w:document {wNs}><w:body>{body}</w:body></w:document>")];
            main.AddNewPart<StyleDefinitionsPart>().Styles = [with($"<w:styles {wNs}/>")];
        }

        stream.Position = 0;
        return [.. new DocumentParser().Parse(stream).Elements];
    }

    static string Describe(IEnumerable<DocumentElement> elements) =>
        string.Join(
            " | ",
            elements.Select(_ => _ switch
            {
                ParagraphElement paragraph => $"[{paragraph.Runs.Text()}]",
                PageBreakElement => "page",
                ColumnBreakElement => "column",
                _ => _.GetType().Name
            }));

    [Test]
    public async Task APageBreak_KeepsTheTextOnEitherSideOfIt() =>
        await Assert.That(Describe(Parse("<w:p><w:r><w:t>End.</w:t><w:br w:type=\"page\"/><w:t>Next</w:t></w:r></w:p>")))
            .IsEqualTo("[End.] | page | [Next]");

    [Test]
    public async Task AColumnBreak_KeepsTheTextOnEitherSideOfIt() =>
        await Assert.That(Describe(Parse("<w:p><w:r><w:t>Left</w:t><w:br w:type=\"column\"/><w:t>Right</w:t></w:r></w:p>")))
            .IsEqualTo("[Left] | column | [Right]");

    // A line break in the same run stays where it is, on its side of the page break.
    [Test]
    public async Task ALineBreak_BesideAPageBreak_IsKept() =>
        await Assert.That(Describe(Parse("<w:p><w:r><w:t>a</w:t><w:br/><w:t>b</w:t><w:br w:type=\"page\"/><w:t>c</w:t></w:r></w:p>")))
            .IsEqualTo("[a\nb] | page | [c]");

    // A column break in a table cell is ignored (DocumentParser.Tables), and its run's text is kept.
    [Test]
    public async Task AColumnBreakInACell_KeepsItsRunsText()
    {
        var elements = Parse(
            "<w:tbl><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid><w:tr><w:tc>" +
            "<w:p><w:r><w:t>A</w:t><w:br w:type=\"column\"/><w:t>B</w:t></w:r></w:p>" +
            "</w:tc></w:tr></w:tbl><w:p/>");
        var cell = elements.OfType<TableElement>().Single().Rows[0].Cells[0];

        await Assert.That(Describe(cell.Content)).IsEqualTo("[AB]");
    }

    [Test]
    public async Task ATrackedPageBreak_BreaksThePage() =>
        await Assert.That(Describe(Parse(
                "<w:p><w:r><w:t>Before</w:t></w:r>" +
                "<w:ins w:id=\"1\" w:author=\"A\" w:date=\"2026-01-01T00:00:00Z\"><w:r><w:br w:type=\"page\"/></w:r></w:ins>" +
                "<w:r><w:t>After</w:t></w:r></w:p>")))
            .IsEqualTo("[Before] | page | [After]");

    [Test]
    public async Task ATrackedLineBreak_IsKept()
    {
        var paragraph = Parse(
                "<w:p><w:ins w:id=\"1\" w:author=\"A\" w:date=\"2026-01-01T00:00:00Z\"><w:r><w:t>a</w:t><w:br/><w:t>b</w:t></w:r></w:ins></w:p>")
            .Paragraph();

        await Assert.That(paragraph.Runs.Text()).IsEqualTo("a\nb");
        await Assert.That(paragraph.Runs.All(_ => _.Properties.IsRevisionMark)).IsTrue();
    }

    // A content control's runs are read the same way: a plain text control printing its cached runs.
    [Test]
    public async Task APageBreak_InAContentControl_KeepsTheTextOnEitherSideOfIt() =>
        await Assert.That(Describe(Parse(
                "<w:p><w:r><w:t xml:space=\"preserve\">Before </w:t></w:r><w:sdt><w:sdtPr><w:text/></w:sdtPr><w:sdtContent>" +
                "<w:r><w:t>End.</w:t><w:br w:type=\"page\"/><w:t>Next</w:t></w:r>" +
                "</w:sdtContent></w:sdt><w:r><w:t xml:space=\"preserve\"> after</w:t></w:r></w:p>")))
            .IsEqualTo("[Before End.] | page | [Next after]");

    [Test]
    public async Task AColumnBreak_InAContentControl_KeepsTheTextOnEitherSideOfIt() =>
        await Assert.That(Describe(Parse(
                "<w:p><w:sdt><w:sdtPr><w:text/></w:sdtPr><w:sdtContent>" +
                "<w:r><w:t>Left</w:t><w:br w:type=\"column\"/><w:t>Right</w:t></w:r>" +
                "</w:sdtContent></w:sdt></w:p>")))
            .IsEqualTo("[Left] | column | [Right]");

    // Each break in the run is taken, not just its first: a line break ahead of a page break.
    [Test]
    public async Task ALineBreak_AheadOfAPageBreak_InAContentControl_IsKept() =>
        await Assert.That(Describe(Parse(
                "<w:p><w:sdt><w:sdtPr><w:text/></w:sdtPr><w:sdtContent>" +
                "<w:r><w:t>a</w:t><w:br/><w:t>b</w:t><w:br w:type=\"page\"/><w:t>c</w:t></w:r>" +
                "</w:sdtContent></w:sdt></w:p>")))
            .IsEqualTo("[a\nb] | page | [c]");

    // A line break in a content control's run stands where it is among the run's text, each of them, rather
    // than one break ahead of all of it.
    [Test]
    public async Task LineBreaks_InAContentControl_StandWhereTheyAre() =>
        await Assert.That(Describe(Parse(
                "<w:p><w:sdt><w:sdtPr><w:text/></w:sdtPr><w:sdtContent>" +
                "<w:r><w:t>a</w:t><w:br/><w:t>b</w:t><w:br/><w:t>c</w:t></w:r>" +
                "<w:r><w:br/><w:t>Sharma</w:t></w:r>" +
                "</w:sdtContent></w:sdt></w:p>")))
            .IsEqualTo("[a\nb\nc\nSharma]");
}
