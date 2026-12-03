// An edit lays the whole document out again, and what was measured of the paragraphs it left alone is
// kept from the layout before (MeasureMemory). The pages have to be those a layout from nothing makes.

public class MeasureMemoryTests
{
    static readonly EditOptions options = new("Ann", DateTimeOffset.UnixEpoch, Track: false);

    static byte[] Twenty { get; } = EditFixtures.Build(
        string.Concat(
            Enumerable.Range(0, 20)
                .Select(_ => EditFixtures.P("", EditFixtures.R($"Paragraph {_}, long enough to run over a line or two of the page it is set on, and then a little more.")))));

    static MeasureMemory Memory()
    {
        var image = ConversionService.ImageOptions(96, Sample.FontDirectory);
        return new(image.FontDirectory, image.FontFallback, image.FontWidthScale);
    }

    static byte[] Typed(byte[] docx, int paragraph, string text)
    {
        var units = DocumentOutline.Read(docx).Paragraphs[paragraph].Units;
        var items = units.Select((unit, index) => new NewItem(index, unit.Editable ? unit.Text + text : null)).ToList();
        return DocumentEditor.Rewrite(docx, paragraph, [new(items)], options).Document;
    }

    static async Task SamePages(PagedDocument found, PagedDocument expected)
    {
        await Assert.That(found.PageCount).IsEqualTo(expected.PageCount);
        for (var index = 0; index < found.PageCount; index++)
        {
            await Assert.That(found.TextLayer(index).Json).IsEqualTo(expected.TextLayer(index).Json);
            await Assert.That(found.RenderPage(index, 72).AsSpan().SequenceEqual(expected.RenderPage(index, 72))).IsTrue();
        }
    }

    [Test]
    public async Task AnEdit_KeepsEveryOtherParagraph_AndTheSamePages()
    {
        var memory = Memory();
        using var first = await PagedDocument.OpenAsync(Twenty, InputFormat.Docx, Sample.FontDirectory, true, Pacer.None, memory: memory);
        await Assert.That(memory.Last).IsEqualTo((20, 0));

        var edited = Typed(Twenty, 7, " Typed.");
        using var remembered = await PagedDocument.OpenAsync(edited, InputFormat.Docx, Sample.FontDirectory, true, Pacer.None, memory: memory);
        using var cold = PagedDocument.Open(edited, InputFormat.Docx, Sample.FontDirectory, traceSources: true);

        await Assert.That(memory.Last).IsEqualTo((20, 19));
        await SamePages(remembered, cold);
    }

    // A paragraph added moves every one after it along, and they are still the paragraphs they were.
    [Test]
    public async Task AParagraphAdded_KeepsThoseBeforeAndAfterIt()
    {
        var memory = Memory();
        using var first = await PagedDocument.OpenAsync(Twenty, InputFormat.Docx, Sample.FontDirectory, true, Pacer.None, memory: memory);

        var body = string.Concat(
            Enumerable.Range(0, 20)
                .Select(_ => EditFixtures.P("", EditFixtures.R($"Paragraph {_}, long enough to run over a line or two of the page it is set on, and then a little more."))));
        var grown = EditFixtures.Build(EditFixtures.P("", EditFixtures.R("A new first paragraph.")) + body);
        using var remembered = await PagedDocument.OpenAsync(grown, InputFormat.Docx, Sample.FontDirectory, true, Pacer.None, memory: memory);
        using var cold = PagedDocument.Open(grown, InputFormat.Docx, Sample.FontDirectory, traceSources: true);

        await Assert.That(memory.Last).IsEqualTo((21, 20));
        await SamePages(remembered, cold);
    }

    // What is kept is kept through one edit after another, the measurer forgetting what the last parse
    // no longer has.
    [Test]
    public async Task EditAfterEdit_ComesToTheSamePages()
    {
        var memory = Memory();
        var docx = Twenty;
        using var first = await PagedDocument.OpenAsync(docx, InputFormat.Docx, Sample.FontDirectory, true, Pacer.None, memory: memory);
        foreach (var paragraph in new[]
                 {
                     3,
                     15,
                     3,
                     19,
                     0
                 })
        {
            docx = Typed(docx, paragraph, " More.");
            using var remembered = await PagedDocument.OpenAsync(docx, InputFormat.Docx, Sample.FontDirectory, true, Pacer.None, memory: memory);
            using var cold = PagedDocument.Open(docx, InputFormat.Docx, Sample.FontDirectory, traceSources: true);

            await Assert.That(memory.Last.Kept).IsEqualTo(19);
            await SamePages(remembered, cold);
        }
    }

    // The sample has tables, lists and pictures: whatever of it is kept, the pages are the same.
    [Test]
    public async Task TheSample_Edited_ComesToTheSamePages()
    {
        var memory = Memory();
        using var first = await PagedDocument.OpenAsync(Sample.DocxBytes, InputFormat.Docx, Sample.FontDirectory, true, Pacer.None, memory: memory);

        var target = DocumentOutline.Read(Sample.DocxBytes)
            .Paragraphs
            .First(_ => _.Part == ReviewPart.Body &&
                        _.Units.Any(_ => _ is
                        {
                            Editable: true,
                            Text.Length: > 20
                        }));
        var edited = Typed(Sample.DocxBytes, target.Ordinal, " Typed.");
        using var remembered = await PagedDocument.OpenAsync(edited, InputFormat.Docx, Sample.FontDirectory, true, Pacer.None, memory: memory);
        using var cold = PagedDocument.Open(edited, InputFormat.Docx, Sample.FontDirectory, traceSources: true);

        await Assert.That(memory.Last.Kept).IsGreaterThan(0);
        await SamePages(remembered, cold);
    }

    // Three tables, the middle one typed into: the other two keep their geometry, and the one typed into,
    // whose row grows a line, is measured again.
    [Test]
    public async Task ATableTypedInto_IsMeasuredAgain_AndTheOthersKept()
    {
        static string Table(int number) =>
            "<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"2000\"/></w:tblGrid>" +
            string.Concat(
                Enumerable.Range(0, 3)
                    .Select(row => "<w:tr>" +
                                   "<w:tc>" + EditFixtures.P("", EditFixtures.R($"Table {number}, row {row}")) + "</w:tc>" +
                                   "<w:tc>" + EditFixtures.P("", EditFixtures.R("short")) + "</w:tc>" +
                                   "</w:tr>")) +
            "</w:tbl>";

        var docx = EditFixtures.Build(
            EditFixtures.P("", EditFixtures.R("Before.")) + Table(0) + EditFixtures.P("", EditFixtures.R("Between.")) + Table(1) +
            EditFixtures.P("", EditFixtures.R("Between.")) + Table(2) + EditFixtures.P("", EditFixtures.R("After.")));
        var memory = Memory();
        using var first = await PagedDocument.OpenAsync(docx, InputFormat.Docx, Sample.FontDirectory, true, Pacer.None, memory: memory);

        // The second table's second row's last cell.
        var cell = DocumentOutline.Read(docx).Paragraphs.First(_ => _.Cell is {Table: 1, Row: 1, Column: 1});
        var edited = Typed(docx, cell.Ordinal, " and enough words more to run over the narrow cell's line and onto another");
        using var remembered = await PagedDocument.OpenAsync(edited, InputFormat.Docx, Sample.FontDirectory, true, Pacer.None, memory: memory);
        using var cold = PagedDocument.Open(edited, InputFormat.Docx, Sample.FontDirectory, traceSources: true);

        await Assert.That(memory.LastTables).IsEqualTo((3, 2));
        await SamePages(remembered, cold);
    }

    // Two paragraphs are measured alike when everything a measurer reads of them is the same, which is
    // said property by property. One added to a paragraph or a run has to be put among those compared
    // or those left out, or it would be passed over without a word.
    [Test]
    public async Task EveryProperty_IsComparedOrLeftOut()
    {
        var named = new[]
            {
                typeof(ParagraphElement),
                typeof(Run),
                typeof(TableElement),
                typeof(TableRow),
                typeof(TableCell)
            }
            .SelectMany(type => type.GetProperties(BindingFlags.Public | BindingFlags.Instance).Select(_ => $"{type.Name}.{_.Name}"))
            .ToList();

        await Assert.That(named.Where(_ => !MeasuredAlike.Compared.Contains(_) && !MeasuredAlike.Ignored.Contains(_))).IsEmpty();
        await Assert.That(MeasuredAlike.Compared.Concat(MeasuredAlike.Ignored).Where(_ => !named.Contains(_))).IsEmpty();
        await Assert.That(MeasuredAlike.Compared.Intersect(MeasuredAlike.Ignored)).IsEmpty();
    }
}
