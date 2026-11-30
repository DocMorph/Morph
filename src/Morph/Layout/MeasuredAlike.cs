/// <summary>
/// Whether two paragraphs, of two parses of a document, are measured alike: everything a measurer reads
/// of the one is the same in the other, so what was measured of the one can stand for the other
/// (<see cref="MeasureMemory"/>).
///
/// It errs one way only. Two paragraphs said to be alike that are not would be set in each other's
/// lines; two said to differ that are alike are measured twice. So whatever cannot be compared cheaply
/// and surely says they differ: a run holding a picture, shapes, a chart, a fraction or a metafile
/// (their content is not compared, only that there is none), and a paragraph rebuilt from another.
/// Where a paragraph came from in the file (<c>Source</c>) is not compared: it says where the text is
/// and nothing of how it is set, and every paragraph after one added or taken out has another.
///
/// Every property of <see cref="ParagraphElement"/> and <see cref="Run"/> is named in
/// <see cref="Compared"/> or <see cref="Ignored"/>, which a test holds to: a property added to either
/// has to be put in one of them, and compared below if it is in the first.
/// </summary>
static class MeasuredAlike
{
    /// <summary>The properties compared, as Type.Property. An object a run may hold is compared as being absent.</summary>
    public static IReadOnlySet<string> Compared { get; } = new HashSet<string>
    {
        "ParagraphElement.Runs",
        "ParagraphElement.Properties",
        "ParagraphElement.IsAnchorOnlyMark",
        "ParagraphElement.IsSectionBreakMark",
        "ParagraphElement.IsCollapsedCellMark",
        "ParagraphElement.RebuiltFrom",
        "ParagraphElement.PropertiesRevised",
        "ParagraphElement.MarkRevised",
        "Run.Text",
        "Run.Properties",
        "Run.InlineImageData",
        "Run.InlineImageRasterFallbackData",
        "Run.InlineImageClipSubpaths",
        "Run.IsTab",
        "Run.PositionalTab",
        "Run.Symbol",
        "Run.FootnoteReferenceId",
        "Run.EndnoteReferenceId",
        "Run.HyperlinkUrl",
        "Run.InlineShapeGroup",
        "Run.InlineChart",
        "Run.InlineFraction",
        "Run.InlineMetafile",
        "Run.PageField",
        "Run.PageFieldNumberFormat",
        "Run.PageFieldBookmark"
    };

    /// <summary>
    /// The properties left out: where the text came from, what is worked out from the rest, and what
    /// describes a picture, which no run compared here has.
    /// </summary>
    public static IReadOnlySet<string> Ignored { get; } = new HashSet<string>
    {
        "ParagraphElement.Source",
        "ParagraphElement.Parsed",
        "Run.Source",
        "Run.InlineImageWidthPoints",
        "Run.InlineImageHeightPoints",
        "Run.InlineImageContentType",
        "Run.InlineImageDescription",
        "Run.InlineImageRasterFallbackContentType",
        "Run.InlineImageRotationDegrees",
        "Run.InlineImageFlipHorizontal",
        "Run.InlineImageFlipVertical",
        "Run.InlineImageCrop",
        "Run.InlineImageColorEffect",
        "Run.InlineImageDuotoneColorHex",
        "Run.InlineImageDuotoneLightColorHex",
        "Run.InlineImageOpacity",
        "Run.InlineImageOutline",
        "Run.InlineImageClipToEllipse",
        "Run.InlineImageEffectExtent"
    };

    public static bool Paragraphs(ParagraphElement before, ParagraphElement now)
    {
        if (before.RebuiltFrom != null ||
            now.RebuiltFrom != null ||
            before.IsAnchorOnlyMark != now.IsAnchorOnlyMark ||
            before.IsSectionBreakMark != now.IsSectionBreakMark ||
            before.IsCollapsedCellMark != now.IsCollapsedCellMark ||
            before.PropertiesRevised != now.PropertiesRevised ||
            before.MarkRevised != now.MarkRevised ||
            before.Runs.Count != now.Runs.Count ||
            !Properties(before.Properties, now.Properties))
        {
            return false;
        }

        for (var index = 0; index < before.Runs.Count; index++)
        {
            if (!Runs(before.Runs[index], now.Runs[index]))
            {
                return false;
            }
        }

        return true;
    }

    // A record compares its members, and a list among them by which list it is: each parse makes a
    // paragraph's tab stops afresh, so they are compared one by one and the rest as the record has it.
    static bool Properties(ParagraphProperties before, ParagraphProperties now)
    {
        if (ReferenceEquals(before, now))
        {
            return true;
        }

        if (!before.TabStops.SequenceEqual(now.TabStops))
        {
            return false;
        }

        var aligned = before with
        {
            TabStops = now.TabStops
        };
        return aligned.Equals(now);
    }

    static bool Runs(Run before, Run now) =>
        Plain(before) &&
        Plain(now) &&
        before.Text == now.Text &&
        before.IsTab == now.IsTab &&
        before.PageField == now.PageField &&
        before.PageFieldNumberFormat == now.PageFieldNumberFormat &&
        before.PageFieldBookmark == now.PageFieldBookmark &&
        before.FootnoteReferenceId == now.FootnoteReferenceId &&
        before.EndnoteReferenceId == now.EndnoteReferenceId &&
        before.HyperlinkUrl == now.HyperlinkUrl &&
        Equals(before.PositionalTab, now.PositionalTab) &&
        Equals(before.Symbol, now.Symbol) &&
        before.Properties.Equals(now.Properties);

    // Text and nothing set in it.
    static bool Plain(Run run) =>
        run.InlineImageData == null &&
        run.InlineImageRasterFallbackData == null &&
        run.InlineImageClipSubpaths == null &&
        run.InlineShapeGroup == null &&
        run.InlineChart == null &&
        run.InlineFraction == null &&
        run.InlineMetafile == null;
}
