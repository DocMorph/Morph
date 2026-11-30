using System.IO.Compression;

/// <summary>
/// Documents hundreds of pages long, for timing what an edit costs. The corpus's longest is eighteen
/// pages, and an edit lays the whole document out again, so what that costs shows only where there is
/// enough of it. Made in memory when asked for; nothing is written to disk.
///
/// Each opens with the same numbered paragraphs ("Paragraph 4 of the benchmark."), for a benchmark to
/// find and type into. Morph.Web.Tests compiles this file too, for the editor's browser benchmark
/// (SnapshotTests.Benchmark.cs), so it uses nothing of either project.
/// </summary>
static class LongDocuments
{
    const string wordNamespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    const string sentence = "The quick brown fox jumps over the lazy dog. ";

    static readonly string filler = string.Concat(Enumerable.Repeat(sentence, 11));

    static readonly string[] words =
    [
        "revenue", "throughput", "allocation", "pipeline", "rendering", "measurement", "baseline",
        "layout", "cadence", "quarterly", "projection", "typography", "resolution", "document",
        "watermark", "benchmark", "converter", "paragraph", "fragment", "resolver"
    ];

    /// <summary>Paragraphs of plain text, each several lines long: eight or so to a page.</summary>
    public static byte[] Text(int paragraphs)
    {
        var body = new StringBuilder();
        AppendParagraphs(body, 1, paragraphs);
        return Build(body);
    }

    /// <summary>
    /// Tables one after another, each under a heading that keeps with it, as a caption or a heading
    /// over a table does. The tables fit their columns to what is in them.
    /// </summary>
    public static byte[] Tables(int tables, int rows)
    {
        var body = new StringBuilder();
        AppendParagraphs(body, 1, 6);
        for (var table = 0; table < tables; table++)
        {
            AppendHeading(body, $"Table {table + 1}", null);
            AppendTable(body, table, rows);
        }

        return Build(body);
    }

    /// <summary>One table, pages long, under a heading that keeps with it.</summary>
    public static byte[] OneTable(int rows) =>
        Tables(1, rows);

    /// <summary>
    /// A table of contents and the chapters it lists: an entry to a chapter, each with a PAGEREF to the
    /// bookmark on the chapter's heading, which only the layout can answer.
    /// </summary>
    public static byte[] Contents(int chapters, int paragraphs)
    {
        var body = new StringBuilder();
        AppendParagraphs(body, 1, 6);
        AppendHeading(body, "Contents", null);
        for (var chapter = 0; chapter < chapters; chapter++)
        {
            body.Append("<w:p><w:pPr><w:tabs><w:tab w:val=\"right\" w:leader=\"dot\" w:pos=\"9000\"/></w:tabs></w:pPr>");
            body.Append($"<w:r><w:t xml:space=\"preserve\">Chapter {chapter + 1}: {Words(chapter, 4)}</w:t></w:r><w:r><w:tab/></w:r>");
            body.Append($"<w:fldSimple w:instr=\" PAGEREF _Toc{chapter} \\h \"><w:r><w:t>0</w:t></w:r></w:fldSimple></w:p>");
        }

        var next = 7;
        for (var chapter = 0; chapter < chapters; chapter++)
        {
            AppendHeading(body, $"Chapter {chapter + 1}: {Words(chapter, 4)}", chapter);
            AppendParagraphs(body, next, paragraphs);
            next += paragraphs;
        }

        return Build(body);
    }

    static void AppendParagraphs(StringBuilder body, int first, int count)
    {
        for (var number = first; number < first + count; number++)
        {
            body.Append($"<w:p><w:r><w:t xml:space=\"preserve\">Paragraph {number} of the benchmark. {filler}</w:t></w:r></w:p>");
        }
    }

    // A heading as Word's are: bold, and kept with what follows it. One a table of contents refers to
    // carries the bookmark it is found by.
    static void AppendHeading(StringBuilder body, string text, int? bookmark)
    {
        body.Append("<w:p><w:pPr><w:keepNext/><w:spacing w:before=\"240\" w:after=\"120\"/></w:pPr>");
        if (bookmark is { } id)
        {
            body.Append($"<w:bookmarkStart w:id=\"{id}\" w:name=\"_Toc{id}\"/>");
        }

        body.Append($"<w:r><w:rPr><w:b/></w:rPr><w:t xml:space=\"preserve\">{text}</w:t></w:r>");
        if (bookmark is { } end)
        {
            body.Append($"<w:bookmarkEnd w:id=\"{end}\"/>");
        }

        body.Append("</w:p>");
    }

    static void AppendTable(StringBuilder body, int seed, int rows)
    {
        const int columns = 6;
        const string edge = "w:val=\"single\" w:sz=\"4\" w:space=\"0\" w:color=\"auto\"";
        body.Append("<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/>");
        body.Append($"<w:tblBorders><w:top {edge}/><w:left {edge}/><w:bottom {edge}/><w:right {edge}/><w:insideH {edge}/><w:insideV {edge}/></w:tblBorders>");
        body.Append("</w:tblPr><w:tblGrid>");
        for (var column = 0; column < columns; column++)
        {
            body.Append("<w:gridCol w:w=\"1500\"/>");
        }

        body.Append("</w:tblGrid>");
        for (var row = 0; row < rows; row++)
        {
            body.Append("<w:tr>");
            for (var column = 0; column < columns; column++)
            {
                body.Append("<w:tc><w:tcPr><w:tcW w:w=\"1500\" w:type=\"dxa\"/></w:tcPr>");
                body.Append($"<w:p><w:r><w:t xml:space=\"preserve\">{Words(seed * 31 + row * columns + column, 1 + (row + column) % 3)}</w:t></w:r></w:p></w:tc>");
            }

            body.Append("</w:tr>");
        }

        // The paragraph Word puts between two tables, without which they are one.
        body.Append("</w:tbl><w:p/>");
    }

    static string Words(int seed, int count)
    {
        var builder = new StringBuilder();
        for (var index = 0; index < count; index++)
        {
            if (index > 0)
            {
                builder.Append(' ');
            }

            builder.Append(words[(seed * 7 + index * 3) % words.Length]);
        }

        return builder.ToString();
    }

    static byte[] Build(StringBuilder body)
    {
        const string section = "<w:sectPr><w:pgSz w:w=\"11906\" w:h=\"16838\"/><w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"720\" w:footer=\"720\" w:gutter=\"0\"/></w:sectPr>";
        using var stream = new MemoryStream();
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true))
        {
            Add(
                archive,
                "[Content_Types].xml",
                "<?xml version=\"1.0\" encoding=\"utf-8\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" +
                "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>" +
                "<Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/></Types>");
            Add(
                archive,
                "_rels/.rels",
                "<?xml version=\"1.0\" encoding=\"utf-8\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"/word/document.xml\"/></Relationships>");
            Add(
                archive,
                "word/document.xml",
                $"<?xml version=\"1.0\" encoding=\"utf-8\"?><w:document xmlns:w=\"{wordNamespace}\"><w:body>{body}{section}</w:body></w:document>");
        }

        return stream.ToArray();
    }

    static void Add(ZipArchive archive, string path, string content)
    {
        var entry = archive.CreateEntry(path, CompressionLevel.Fastest);
        using var writer = new StreamWriter(entry.Open(), new UTF8Encoding(false));
        writer.Write(content);
    }
}
