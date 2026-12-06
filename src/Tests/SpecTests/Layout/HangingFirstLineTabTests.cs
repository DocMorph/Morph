/// <summary>
/// Where a tab sends the text after it on a hanging first line, and after a second tab. Word resolves a
/// tab on a hanging first line from where that line starts (LeftIndent − hanging), and the hanging
/// indent is an implicit Left stop there: "5.1⇥De" with left=570 hanging=570 sets "De" at the
/// LeftIndent, ahead of the paragraph's own centre stop. And a second tab straight after a first goes on
/// to the next default stop, even where the pen the first left, rounded onto the pixel grid, falls a
/// hair short of the stop it reached.
/// </summary>
public class HangingFirstLineTabTests
{
    static readonly CanonicalParagraphMeasurer measurer = LayoutTestFonts.Measurer;

    // One layout pixel: the grid a line's segments are set on
    const float pixelPoints = 0.6f;

    static readonly RunProperties font = new()
    {
        FontFamily = "Arial",
        FontSizePoints = 11
    };

    static Run Text(string text) =>
        new()
        {
            Text = text,
            Properties = font
        };

    static Run Tab() =>
        new()
        {
            Text = "\t",
            IsTab = true,
            Properties = font
        };

    // The run holding the text, on the paragraph's first line; its X is from the start of the line's text
    static LaidOutRun RunOf(ParagraphElement paragraph, string text, CanonicalParagraphMeasurer? with = null) =>
        (with ?? measurer).LayoutLineContents(paragraph, 451)[0].Runs.First(run => run.Text.StartsWith(text));

    static float XOf(ParagraphElement paragraph, string text) =>
        RunOf(paragraph, text).X;

    // "5.1⇥De vereniging zal" hanging 28.5pt from a 28.5pt LeftIndent, with a centre stop at 207.65pt
    static ParagraphElement Hanging() =>
        new()
        {
            Properties = new()
            {
                LeftIndentPoints = 28.5,
                HangingIndentPoints = 28.5,
                TabStops =
                [
                    new()
                    {
                        PositionPoints = 207.65,
                        Alignment = TabAlignment.Center
                    },
                    new()
                    {
                        PositionPoints = 415.3,
                        Alignment = TabAlignment.Right
                    }
                ]
            },
            Runs = [Text("5.1"), Tab(), Text("De vereniging zal")]
        };

    // The first line starts at the margin, so the LeftIndent is 28.5pt into it
    [Test]
    public async Task A_tab_on_a_hanging_first_line_stops_at_the_left_indent() =>
        await Assert.That(XOf(Hanging(), "De")).IsEqualTo(28.5f).Within(pixelPoints);

    // w:noTabHangInd takes the hanging indent's stop away: the tab goes on to the centre stop, which
    // centres the text after it on 207.65pt.
    [Test]
    public async Task Without_the_hanging_indent_stop_the_tab_goes_to_the_paragraphs_own()
    {
        var noHangingStop = new CanonicalParagraphMeasurer(
            LayoutTestFonts.Resolve,
            compatibility: new()
            {
                NoHangingIndentTabStop = true
            });

        var run = RunOf(Hanging(), "De", noHangingStop);
        await Assert.That(run.X + run.Width / 2).IsEqualTo(207.65f).Within(pixelPoints);
    }

    // The parser reads w:noTabHangInd from settings.xml's w:compat, on/off as Word reads it.
    [Test]
    [Arguments("<w:noTabHangInd/>", true)]
    [Arguments("<w:noTabHangInd w:val=\"0\"/>", false)]
    [Arguments("", false)]
    public async Task The_parser_reads_the_hanging_indent_stop_setting(string compat, bool expected)
    {
        const string ns = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";
        using var stream = new MemoryStream();
        using (var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Create(stream, DocumentFormat.OpenXml.WordprocessingDocumentType.Document))
        {
            var main = package.AddMainDocumentPart();
            Write(main, $"<w:document {ns}><w:body><w:p><w:r><w:t>Text</w:t></w:r></w:p></w:body></w:document>");
            Write(main.AddNewPart<DocumentFormat.OpenXml.Packaging.DocumentSettingsPart>(), $"<w:settings {ns}><w:compat>{compat}</w:compat></w:settings>");
        }

        stream.Position = 0;
        var document = new DocumentParser().Parse(stream);
        await Assert.That(document.Compatibility.NoHangingIndentTabStop).IsEqualTo(expected);

        static void Write(DocumentFormat.OpenXml.Packaging.OpenXmlPart part, string xml)
        {
            using var writer = new StreamWriter(part.GetStream(FileMode.Create));
            writer.Write(xml);
        }
    }

    // A first line indented 36pt starts 36pt into the measure, and stops are measured from the margin:
    // a Left stop at 100pt is 64pt into the line.
    [Test]
    public async Task A_tab_on_an_indented_first_line_is_measured_from_the_margin()
    {
        var paragraph = new ParagraphElement
        {
            Properties = new()
            {
                FirstLineIndentPoints = 36,
                TabStops =
                [
                    new()
                    {
                        PositionPoints = 100
                    }
                ]
            },
            Runs = [Text("A"), Tab(), Text("Beyond")]
        };

        await Assert.That(XOf(paragraph, "Beyond")).IsEqualTo(64f).Within(pixelPoints);
    }

    // A list paragraph's first line sets its text past its marker: "1." with a tab suffix and no hanging
    // indent puts the text at the next default stop, 36pt. A tab in that text to a Left stop at 100pt
    // then sets what follows it 64pt into the text.
    [Test]
    public async Task A_tab_in_a_list_paragraphs_text_is_measured_from_the_margin()
    {
        var paragraph = new ParagraphElement
        {
            Properties = new()
            {
                DefaultTabStopPoints = 36,
                Numbering = new()
                {
                    Text = "1.",
                    Suffix = ListMarkerSuffix.Tab
                },
                TabStops =
                [
                    new()
                    {
                        PositionPoints = 100
                    }
                ]
            },
            Runs = [Text("A"), Tab(), Text("Beyond")]
        };

        await Assert.That(measurer.MarkerTextShift(paragraph)).IsEqualTo(36f).Within(pixelPoints);
        await Assert.That(XOf(paragraph, "Beyond")).IsEqualTo(64f).Within(pixelPoints);
    }

    [Test]
    public async Task A_second_tab_goes_on_to_the_next_default_stop()
    {
        var paragraph = new ParagraphElement
        {
            Properties = new()
            {
                DefaultTabStopPoints = 39.7
            },
            Runs = [Text("Bijl:"), Tab(), Tab(), Text("Pensioenregeling")]
        };

        await Assert.That(XOf(paragraph, "Pensioenregeling")).IsEqualTo(79.4f).Within(pixelPoints);
    }
}
