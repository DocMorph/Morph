/// <summary>
/// Headers, footers and page numbers per section, against the three Word-rendered fixtures the rules
/// were read from (2026-09-06): <c>section_header_inheritance</c> (a section takes the previous
/// section's part of any type it does not declare), <c>section_numbering_even_odd</c> (restarts,
/// formats, SECTIONPAGES, the bare filler page a restart of the wrong parity gets under
/// <c>w:evenAndOddHeaders</c>, and even pages showing nothing when their section has no even part) and
/// <c>section_numbering</c> (the same document without the setting: no filler, even parts ignored).
/// </summary>
public class SectionBandTests
{
    static string Fixture(string name) => ProjectFiles.ProjectDirectory + "Inputs" + "word" + name + "input.docx";

    static LaidOutDocument Layout(string name)
    {
        var document = new DocumentParser().Parse(Fixture(name));
        return new Fragmenter(LayoutTestFonts.Measurer)
            .Layout(
                document.Elements,
                document.PageSettings,
                document.Header,
                document.Footer,
                document.FirstPageHeader,
                document.FirstPageFooter,
                document.EvenPageHeader,
                document.EvenPageFooter,
                DocumentNotes.From(document));
    }

    // The band text of a page: every run above the body's first line or below its last, joined.
    static string Bands(LaidOutPage page, bool header)
    {
        var lines = page.Items.OfType<PlacedLine>().ToList();
        var band = lines.Where(_ =>
        {
            if (header)
            {
                return _.Y < 60;
            }

            return _.Y > 700;
        });
        return string.Concat(band.SelectMany(_ => _.Runs).Select(_ => _.Text)).Trim();
    }

    [Test]
    public async Task A_section_inherits_each_undeclared_part_from_the_previous_section()
    {
        var laidOut = Layout("section_header_inheritance");

        await Assert.That(laidOut.Pages.Count).IsEqualTo(6);
        await Assert.That(Bands(laidOut.Pages[0], true)).IsEqualTo("S1 HEADER FIRST");
        await Assert.That(Bands(laidOut.Pages[0], false)).IsEqualTo("S1 FOOTER FIRST");
        await Assert.That(Bands(laidOut.Pages[1], true)).IsEqualTo("S1 HEADER EVEN");
        await Assert.That(Bands(laidOut.Pages[1], false)).IsEqualTo("S1 FOOTER EVEN");
        // Section 2 declares only a default header: its footer and even header come from section 1.
        await Assert.That(Bands(laidOut.Pages[2], true)).IsEqualTo("S2 HEADER DEFAULT");
        await Assert.That(Bands(laidOut.Pages[2], false)).IsEqualTo("S1 FOOTER DEFAULT");
        await Assert.That(Bands(laidOut.Pages[3], true)).IsEqualTo("S1 HEADER EVEN");
        await Assert.That(Bands(laidOut.Pages[3], false)).IsEqualTo("S1 FOOTER EVEN");
        // Section 3 declares nothing and sets w:titlePg: its first page takes section 1's first-page
        // parts through section 2, which never declared them.
        await Assert.That(Bands(laidOut.Pages[4], true)).IsEqualTo("S1 HEADER FIRST");
        await Assert.That(Bands(laidOut.Pages[4], false)).IsEqualTo("S1 FOOTER FIRST");
        await Assert.That(Bands(laidOut.Pages[5], true)).IsEqualTo("S1 HEADER EVEN");
    }

    [Test]
    public async Task Numbering_restarts_per_section_with_a_filler_page_for_a_wrong_parity_restart()
    {
        var laidOut = Layout("section_numbering_even_odd");

        // v, vi, vii | filler | 1, 2, 3 | 4, 5 — nine pages, the filler bare.
        await Assert.That(laidOut.Pages.Count).IsEqualTo(9);
        await Assert.That(Bands(laidOut.Pages[0], false)).IsEqualTo("FOOTER page=v numpages=9 sectionpages=3");
        await Assert.That(Bands(laidOut.Pages[1], false)).IsEqualTo("");
        await Assert.That(Bands(laidOut.Pages[1], true)).IsEqualTo("HEADER EVEN");
        await Assert.That(Bands(laidOut.Pages[2], false)).IsEqualTo("FOOTER page=vii numpages=9 sectionpages=3");
        await Assert.That(laidOut.Pages[3].Items.Count).IsEqualTo(0);
        await Assert.That(Bands(laidOut.Pages[4], true)).IsEqualTo("HEADER ODD");
        await Assert.That(Bands(laidOut.Pages[4], false)).IsEqualTo("FOOTER page=1 numpages=9 sectionpages=3");
        await Assert.That(Bands(laidOut.Pages[6], false)).IsEqualTo("FOOTER page=3 numpages=9 sectionpages=3");
        await Assert.That(Bands(laidOut.Pages[7], true)).IsEqualTo("HEADER EVEN");
        await Assert.That(Bands(laidOut.Pages[8], false)).IsEqualTo("FOOTER page=5 numpages=9 sectionpages=2");
    }

    [Test]
    public async Task Without_even_and_odd_headers_the_even_parts_are_ignored_and_no_filler_is_inserted()
    {
        var laidOut = Layout("section_numbering");

        await Assert.That(laidOut.Pages.Count).IsEqualTo(8);
        foreach (var page in laidOut.Pages)
        {
            await Assert.That(Bands(page, true)).IsEqualTo("HEADER ODD");
        }

        await Assert.That(Bands(laidOut.Pages[1], false)).IsEqualTo("FOOTER page=vi numpages=8 sectionpages=3");
        await Assert.That(Bands(laidOut.Pages[3], false)).IsEqualTo("FOOTER page=1 numpages=8 sectionpages=3");
        await Assert.That(Bands(laidOut.Pages[7], false)).IsEqualTo("FOOTER page=5 numpages=8 sectionpages=2");
    }

    static Run TextRun(string text) =>
        new()
        {
            Text = text,
            Properties = new()
            {
                FontFamily = "Calibri",
                FontSizePoints = 12
            }
        };

    static ParagraphElement Text(string text) =>
        new()
        {
            Runs = [TextRun(text)],
            Properties = new()
        };

    static Run PageRun() =>
        new()
        {
            Text = "0",
            PageField = PageFieldKind.Page,
            Properties = new()
            {
                FontFamily = "Calibri",
                FontSizePoints = 12
            }
        };

    // A "- PAGE -" footer, led by `name` where it is not the default one.
    static HeaderFooterContent PageFooter(string name) =>
        new()
        {
            Elements =
            [
                new ParagraphElement
                {
                    Runs = [TextRun($"{name}- "), PageRun(), TextRun(" -")],
                    Properties = new()
                }
            ]
        };

    static PageSettings Section(bool evenAndOddHeaders, int columns = 1, int? start = null) =>
        new()
        {
            WidthPoints = 612,
            HeightPoints = 792,
            ColumnCount = columns,
            PageNumberStart = start,
            Bands = new()
            {
                Footer = PageFooter(""),
                EvenPageFooter = PageFooter("even "),
                EvenAndOddHeaders = evenAndOddHeaders
            }
        };

    // A section restarting its page numbers keeps the restart on its first page when a continuous
    // break on that page leads into a section of another column count. A patents journal converted
    // from PDF starts a section on a new page at 5274 and breaks at once into three columns, and
    // Morph read the page as its physical number, since the continuous break adopts its columns at
    // once and the page was recorded with the three-column section's settings, which restart
    // nothing. The page's number is the section it starts in (_probe_contcols, below, has Word print
    // 7 there): the continuous section only carries it on.
    //
    // With w:evenAndOddHeaders, a restart at 7 reached on page 2 gets the bare filler page first
    // (_probe_sect_b), so the restart lands on page 3 and the even page after it takes the even
    // footer.
    [Test]
    [Arguments(false)]
    [Arguments(true)]
    public async Task A_restart_holds_on_a_page_a_continuous_break_gives_new_columns(bool evenAndOddHeaders)
    {
        var laidOut = new Fragmenter(LayoutTestFonts.Measurer)
            .Layout(
                [
                    Text("section one"),
                    new SectionBreakElement
                    {
                        BreakType = SectionBreakType.NextPage,
                        NewSectionSettings = Section(evenAndOddHeaders, start: 7)
                    },
                    Text("section two"),
                    new SectionBreakElement
                    {
                        BreakType = SectionBreakType.Continuous,
                        NewSectionSettings = Section(evenAndOddHeaders, columns: 3)
                    },
                    Text("section three"),
                    new PageBreakElement(),
                    Text("section three, page two")
                ],
                Section(evenAndOddHeaders));

        if (evenAndOddHeaders)
        {
            await Assert.That(laidOut.Pages.Count).IsEqualTo(4);
            await Assert.That(Bands(laidOut.Pages[0], false)).IsEqualTo("- 1 -");
            await Assert.That(laidOut.Pages[1].Items.Count).IsEqualTo(0);
            await Assert.That(Bands(laidOut.Pages[2], false)).IsEqualTo("- 7 -");
            await Assert.That(Bands(laidOut.Pages[3], false)).IsEqualTo("even - 8 -");
            return;
        }

        await Assert.That(laidOut.Pages.Count).IsEqualTo(3);
        await Assert.That(Bands(laidOut.Pages[0], false)).IsEqualTo("- 1 -");
        await Assert.That(Bands(laidOut.Pages[1], false)).IsEqualTo("- 7 -");
        await Assert.That(Bands(laidOut.Pages[2], false)).IsEqualTo("- 8 -");
    }

    // The same for the document's first section, whose restart comes with the settings the layout
    // starts from rather than with a break.
    [Test]
    public async Task The_first_section_restart_holds_on_a_page_a_continuous_break_gives_new_columns()
    {
        var laidOut = new Fragmenter(LayoutTestFonts.Measurer)
            .Layout(
                [
                    Text("section one"),
                    new SectionBreakElement
                    {
                        BreakType = SectionBreakType.Continuous,
                        NewSectionSettings = Section(false, columns: 3)
                    },
                    Text("section two"),
                    new PageBreakElement(),
                    Text("section two, page two")
                ],
                Section(false, start: 5));

        await Assert.That(laidOut.Pages.Count).IsEqualTo(2);
        await Assert.That(Bands(laidOut.Pages[0], false)).IsEqualTo("- 5 -");
        await Assert.That(Bands(laidOut.Pages[1], false)).IsEqualTo("- 6 -");
    }

    static HeaderFooterContent Named(string text) =>
        new()
        {
            Elements = [Text(text)]
        };

    static PageSettings Section(string name, int columns = 1, int? start = null, bool titlePage = false) =>
        new()
        {
            WidthPoints = 612,
            HeightPoints = 792,
            ColumnCount = columns,
            PageNumberStart = start,
            DifferentFirstPage = titlePage,
            Bands = new()
            {
                Header = Named($"{name}-HDR"),
                Footer = PageFooter($"{name}-FTR "),
                FirstPageHeader = Named("S1-FIRST-HDR"),
                FirstPageFooter = PageFooter("S1-FIRST-FTR ")
            }
        };

    // A page that a continuous break gives a new column count shows the header and footer of the
    // section it STARTS in, as a page the break leaves at one column does (_probe_contband,
    // docs/word-features.md), title page and page number included. Word-probed 2026-12-09
    // (_probe_contcols, read off the XPS): section 1 sets w:titlePg and breaks continuously into three
    // columns on page 1, which shows S1-FIRST-HDR and "S1-FIRST-FTR - 1 -"; section 2 spills onto page
    // 2, which shows its own; section 3 starts page 3 restarting at 7 and breaks at once into three
    // columns, and page 3 shows S3-HDR and "S3-FTR - 7 -"; section 4's pair starts on page 4, at 8.
    // Morph drew section 2's and section 4's there, since the continuous break adopts its columns at
    // once and the page was recorded with that section's settings.
    [Test]
    public async Task A_page_a_continuous_break_gives_new_columns_shows_the_bands_of_the_section_it_starts_in()
    {
        var laidOut = new Fragmenter(LayoutTestFonts.Measurer)
            .Layout(
                [
                    Text("SECTION ONE"),
                    new SectionBreakElement
                    {
                        BreakType = SectionBreakType.Continuous,
                        NewSectionSettings = Section("S2", columns: 3)
                    },
                    Text("SECTION TWO"),
                    new PageBreakElement(),
                    Text("SECTION TWO continues"),
                    new SectionBreakElement
                    {
                        BreakType = SectionBreakType.NextPage,
                        NewSectionSettings = Section("S3", start: 7)
                    },
                    Text("SECTION THREE"),
                    new SectionBreakElement
                    {
                        BreakType = SectionBreakType.Continuous,
                        NewSectionSettings = Section("S4", columns: 3)
                    },
                    Text("SECTION FOUR"),
                    new PageBreakElement(),
                    Text("SECTION FOUR continues")
                ],
                Section("S1", titlePage: true));

        await Assert.That(laidOut.Pages.Count).IsEqualTo(4);
        await Assert.That(Bands(laidOut.Pages[0], true)).IsEqualTo("S1-FIRST-HDR");
        await Assert.That(Bands(laidOut.Pages[0], false)).IsEqualTo("S1-FIRST-FTR - 1 -");
        await Assert.That(Bands(laidOut.Pages[1], true)).IsEqualTo("S2-HDR");
        await Assert.That(Bands(laidOut.Pages[1], false)).IsEqualTo("S2-FTR - 2 -");
        await Assert.That(Bands(laidOut.Pages[2], true)).IsEqualTo("S3-HDR");
        await Assert.That(Bands(laidOut.Pages[2], false)).IsEqualTo("S3-FTR - 7 -");
        await Assert.That(Bands(laidOut.Pages[3], true)).IsEqualTo("S4-HDR");
        await Assert.That(Bands(laidOut.Pages[3], false)).IsEqualTo("S4-FTR - 8 -");
    }

    static ParagraphElement PageText(string label) =>
        new()
        {
            Runs = [TextRun($"{label} "), PageRun()],
            Properties = new()
        };

    static PlacedLine Line(LaidOutPage page, string text) =>
        page.Items.OfType<PlacedLine>().Single(_ => string.Concat(_.Runs.Select(_ => _.Text)) == text);

    // A CONTINUOUS section's restart does not renumber the page it begins on: that page reads the
    // number of the section it started in, in its footer and in a body field of the new section alike,
    // and the page after counts on from the restart. The page is its starting section's in the rest
    // too — its page border, and so its settings — while the new section's columns hold from the break
    // down. Word-probed 2026-12-09 (_probe_contrestart, read off the XPS, borders off the PNGs): section
    // 2 begins on page 1 at w:start="20", and page 1 reads 1 and page 2 21; next-page section 3 runs on
    // to 22; section 4 begins on page 3 in three columns at w:start="40", and page 4 reads 41. Pages 1
    // and 3 carry sections 1's and 3's borders. Morph ignored a continuous restart, numbering the pages
    // 1 to 4, and painted page 3 with section 4's border.
    [Test]
    public async Task A_continuous_section_restart_numbers_the_page_after_the_one_it_begins_on()
    {
        var one = Section("S1");
        var three = Section("S3");
        var four = Section("S4", columns: 3, start: 40);
        var laidOut = new Fragmenter(LayoutTestFonts.Measurer)
            .Layout(
                [
                    Text("SECTION ONE"),
                    new SectionBreakElement
                    {
                        BreakType = SectionBreakType.Continuous,
                        NewSectionSettings = Section("S2", start: 20)
                    },
                    PageText("S2"),
                    new PageBreakElement(),
                    PageText("S2"),
                    new SectionBreakElement
                    {
                        BreakType = SectionBreakType.NextPage,
                        NewSectionSettings = three
                    },
                    Text("SECTION THREE"),
                    new SectionBreakElement
                    {
                        BreakType = SectionBreakType.Continuous,
                        NewSectionSettings = four
                    },
                    PageText("S4"),
                    new PageBreakElement(),
                    PageText("S4")
                ],
                one);

        await Assert.That(laidOut.Pages.Count).IsEqualTo(4);
        await Assert.That(Bands(laidOut.Pages[0], false)).IsEqualTo("S1-FTR - 1 -");
        await Assert.That(Line(laidOut.Pages[0], "S2 1")).IsNotNull();
        await Assert.That(Bands(laidOut.Pages[1], false)).IsEqualTo("S2-FTR - 21 -");
        await Assert.That(Line(laidOut.Pages[1], "S2 21")).IsNotNull();
        await Assert.That(Bands(laidOut.Pages[2], false)).IsEqualTo("S3-FTR - 22 -");
        await Assert.That(Line(laidOut.Pages[2], "S4 22")).IsNotNull();
        await Assert.That(Bands(laidOut.Pages[3], false)).IsEqualTo("S4-FTR - 41 -");
        await Assert.That(Line(laidOut.Pages[3], "S4 41")).IsNotNull();

        await Assert.That(laidOut.Pages[0].Settings).IsSameReferenceAs(one);
        await Assert.That(laidOut.Pages[2].Settings).IsSameReferenceAs(three);
        var page = laidOut.Pages[2];
        await Assert.That(page.ColumnsAt(Line(page, "SECTION THREE").Y)).IsSameReferenceAs(three);
        await Assert.That(page.ColumnsAt(Line(page, "S4 22").Y)).IsSameReferenceAs(four);
        await Assert.That(laidOut.Pages[3].Settings).IsSameReferenceAs(four);
        await Assert.That(laidOut.Pages[3].ColumnRegions.Count).IsEqualTo(0);
    }

    static HeaderFooterContent Band(int lines, string name) =>
        new()
        {
            Elements = [.. Enumerable.Range(1, lines).Select(DocumentElement (_) => Text($"{name} {_}"))]
        };

    static float BodyTop(LaidOutPage page, string text) =>
        page.Items.OfType<PlacedLine>().First(_ => string.Concat(_.Runs.Select(_ => _.Text)) == text).Y;

    // A page's body clears the header THAT page shows. Six lines of header reach well past a 72pt top
    // margin from a 36pt header distance; one line stays inside it. menus/01 is the corpus case: its
    // third page's body sat a tall first-page header's worth out of place until each page asked.
    [Test]
    [Arguments(6, 1)]
    [Arguments(1, 6)]
    public async Task Each_page_reserves_room_for_the_header_it_shows(int firstLines, int laterLines)
    {
        var page = new PageSettings
        {
            WidthPoints = 612,
            HeightPoints = 792,
            MarginTop = 72,
            MarginBottom = 72,
            MarginLeft = 72,
            MarginRight = 72,
            HeaderDistance = 36,
            DifferentFirstPage = true
        };
        var laidOut = new Fragmenter(LayoutTestFonts.Measurer)
            .Layout(
                [Text("body one"), new PageBreakElement(), Text("body two"), new PageBreakElement(), Text("body three")],
                page,
                header: Band(laterLines, "later"),
                firstPageHeader: Band(firstLines, "first"));

        var tall = BodyTop(laidOut.Pages[firstLines > laterLines ? 0 : 1], firstLines > laterLines ? "body one" : "body two");
        var plain = BodyTop(laidOut.Pages[firstLines > laterLines ? 1 : 0], firstLines > laterLines ? "body two" : "body one");

        await Assert.That(plain).IsEqualTo(72f).Within(0.01f);
        await Assert.That(tall).IsGreaterThan(100f);
        await Assert.That(BodyTop(laidOut.Pages[2], "body three")).IsEqualTo(BodyTop(laidOut.Pages[1], "body two")).Within(0.01f);
    }
}
