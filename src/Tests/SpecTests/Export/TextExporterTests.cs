/// <summary>
/// Tests for <see cref="TextExporter"/>, the converter's .txt download.
/// </summary>
public class TextExporterTests
{
    static string Text(params DocumentElement[] elements) =>
        Text(Doc(elements));

    static string Text(ParsedDocument document) =>
        TextExporter.Export(document, new());

    [Test]
    public async Task Paragraphs_SeparatedByBlankLine() =>
        await Assert.That(Text(Para(TextRun("First")), Para(TextRun("Second")))).IsEqualTo("First\n\nSecond\n");

    [Test]
    public async Task Heading_ThenParagraph() =>
        await Assert.That(Text(Heading(1, "Title"), Para(TextRun("Body")))).IsEqualTo("Title\n\nBody\n");

    [Test]
    public async Task Empty_ProducesEmptyString() =>
        await Assert.That(Text()).IsEqualTo(string.Empty);

    [Test]
    public async Task InlineFormatting_IsFlattened() =>
        await Assert.That(Text(Para(TextRun("A "), TextRun("bold", bold: true), TextRun(" and "), TextRun("italic", italic: true), TextRun(" word")))).IsEqualTo("A bold and italic word\n");

    [Test]
    public async Task LineBreak_BecomesNewline() =>
        await Assert.That(Text(Para(TextRun("Line1"), TextRun("\n"), TextRun("Line2")))).IsEqualTo("Line1\nLine2\n");

    [Test]
    public async Task Whitespace_Collapses() =>
        await Assert.That(Text(Para(TextRun("  lots   of"), TextRun("   space  ")))).IsEqualTo("lots of space\n");

    /// <summary>
    /// A tab reads as a space, whether or not the paragraph declares the stop it goes to: the HTML
    /// export set a tabbed paragraph's segments in boxes side by side, and the text read off it ran
    /// a contents entry's title into its page number ("Introduction1").
    /// </summary>
    [Test]
    public async Task Tab_ReadsAsSpace()
    {
        var paragraph = new ParagraphElement
        {
            Runs =
            [
                TextRun("Introduction"),
                new()
                {
                    Text = "\t",
                    IsTab = true
                },
                TextRun("1")
            ],
            Properties = new()
            {
                TabStops =
                [
                    new()
                    {
                        PositionPoints = 400,
                        Alignment = TabAlignment.Right,
                        Leader = TabLeader.Dot
                    }
                ]
            }
        };

        await Assert.That(Text(paragraph)).IsEqualTo("Introduction 1\n");
    }

    [Test]
    public async Task HiddenRuns_AreLeftOut() =>
        await Assert.That(Text(Para(TextRun("shown "), new()
        {
            Text = "hidden ",
            Properties = new()
            {
                Hidden = true
            }
        }, TextRun("too")))).IsEqualTo("shown too\n");

    /// <summary>
    /// A page number reads as a one-page document's, as the HTML export writes it.
    /// </summary>
    [Test]
    public async Task PageField_ReadsAsPageOne() =>
        await Assert.That(Text(Para(TextRun("Page "), new()
        {
            Text = "7",
            PageField = PageFieldKind.Page
        }))).IsEqualTo("Page 1\n");

    [Test]
    public async Task ListItems_GetBullets() =>
        await Assert.That(Text(ListItem("•", 18, "One"), ListItem("•", 18, "Two"))).IsEqualTo("- One\n- Two\n");

    [Test]
    public async Task OrderedList_GetsBulletsToo() =>
        await Assert.That(Text(ListItem("1.", 18, "One"), ListItem("2.", 18, "Two"))).IsEqualTo("- One\n- Two\n");

    [Test]
    public async Task NestedList_ItemsInOrder() =>
        await Assert.That(Text(ListItem("1.", 18, "outer one"), ListItem("•", 54, "inner"), ListItem("2.", 18, "outer two"))).IsEqualTo("- outer one\n- inner\n- outer two\n");

    [Test]
    public async Task List_PartedFromWhatFollows() =>
        await Assert.That(Text(ListItem("•", 18, "One"), Para(TextRun("After")))).IsEqualTo("- One\n\nAfter\n");

    [Test]
    public async Task TableCells_AreTabSeparatedByRow() =>
        await Assert.That(Text(Table(Row(header: true, "A", "B"), Row(header: false, "C", "D")), Para(TextRun("After")))).IsEqualTo("A\tB\nC\tD\n\nAfter\n");

    /// <summary>
    /// An empty cell still holds its column, between others; at the end of a row it is trimmed.
    /// </summary>
    [Test]
    public async Task EmptyCell_HoldsItsColumn() =>
        await Assert.That(Text(Table(Row(header: false, "A", "", "C", "")))).IsEqualTo("A\t\tC\n");

    [Test]
    public async Task MergedCell_IsLeftOut() =>
        await Assert.That(Text(Table(
            new TableRow
            {
                Cells = [Cell("tall", merge: VerticalMergeType.Restart), Cell("r1")]
            },
            new TableRow
            {
                Cells = [Cell("", merge: VerticalMergeType.Continue), Cell("r2")]
            }))).IsEqualTo("tall\tr1\nr2\n");

    /// <summary>
    /// A cell of one line reads on in its row however many empty paragraphs it has: the HTML export
    /// set a cell's closing empty paragraph as a line of its own, and the text read off it broke
    /// every such row into a paragraph per cell.
    /// </summary>
    [Test]
    public async Task OneLineCell_ReadsOnInItsRow() =>
        await Assert.That(Text(Table(
            new TableRow
            {
                Cells =
                [
                    new()
                    {
                        Content = [Para(TextRun("Date:")), Para()]
                    },
                    Cell("1/9/23")
                ]
            }))).IsEqualTo("Date:\t1/9/23\n");

    /// <summary>
    /// Each line of a cell of more starts a line of its own, and an empty paragraph between two is
    /// a blank line.
    /// </summary>
    [Test]
    public async Task CellOfLines_TakesALineEach() =>
        await Assert.That(Text(Table(
            new TableRow
            {
                Cells =
                [
                    Cell("Name"),
                    new()
                    {
                        Content = [Para(TextRun("first")), Para(), Para(TextRun("second")), Para()]
                    },
                    Cell("last")
                ]
            }))).IsEqualTo("Name\nfirst\n\nsecond\nlast\n");

    [Test]
    public async Task HorizontalRule() =>
        await Assert.That(Text(Para(TextRun("above")), new HorizontalRuleElement(), Para(TextRun("below")))).IsEqualTo("above\n\n----------\nbelow\n");

    /// <summary>
    /// Footnote and endnote citations are numbered together in reference order, a repeat keeps its
    /// number, and the notes follow the body as a list.
    /// </summary>
    [Test]
    public async Task FootnotesAndEndnotes() =>
        await Assert.That(Text(new ParsedDocument
        {
            PageSettings = new(),
            Elements =
            [
                Para(TextRun("See note"), FootnoteRef("1"), TextRun(" and"), EndnoteRef("1"), TextRun(".")),
                Para(TextRun("Reuse"), FootnoteRef("1"), TextRun(" here."))
            ],
            Footnotes =
            [
                new()
                {
                    Id = "1",
                    Text = "The footnote body."
                }
            ],
            Endnotes =
            [
                new()
                {
                    Id = "1",
                    Text = "The endnote body."
                }
            ]
        })).IsEqualTo("See note1 and2.\n\nReuse1 here.\n\n- The footnote body.\n- The endnote body.\n");

    [Test]
    public async Task HeaderAndFooter_FrameTheBody() =>
        await Assert.That(Text(new ParsedDocument
        {
            PageSettings = new(),
            Header = new()
            {
                Elements = [Para(TextRun("Header"))]
            },
            Footer = new()
            {
                Elements = [Para(TextRun("Footer"))]
            },
            Elements = [Para(TextRun("Body"))]
        })).IsEqualTo("Header\n\nBody\n\nFooter\n");
}
