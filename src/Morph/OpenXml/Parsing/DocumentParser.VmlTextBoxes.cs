using OoxmlRun = DocumentFormat.OpenXml.Wordprocessing.Run;

/// <summary>
/// Legacy VML text boxes. Word 2007, and later Words saving in Word 97-2003 compatibility mode,
/// write a text box as a <c>w:pict</c> holding a <c>v:shape</c> with a <c>v:textbox</c>, without the
/// DrawingML twin a 2010+ document carries in an <c>mc:AlternateContent</c>. Morph draws no VML, so the
/// box's text was lost; here it is read as a <see cref="FloatingTextBoxElement"/>, placed as the shape's
/// CSS style says (<see cref="OlePreviewParser.Float"/>), framed and filled as VML says. Only the box and
/// its text: the shape's geometry, gradients, shadows and the like are not drawn.
/// </summary>
sealed partial class DocumentParser
{
    const string vmlNamespace = "urn:schemas-microsoft-com:vml";

    /// <summary>
    /// The VML text boxes in a run, in document order. A box inside an <c>mc:AlternateContent</c> whose
    /// other branch holds a <c>w:drawing</c> is skipped: that drawing is the box, and is drawn instead. So
    /// is a box in a text box nested in this run's, which that box's own paragraphs read.
    /// </summary>
    List<FloatingTextBoxElement> ParseVmlTextBoxes(OoxmlRun run, MainDocumentPart mainPart)
    {
        List<FloatingTextBoxElement>? result = null;
        foreach (var textBox in run.Descendants())
        {
            if (textBox is not {LocalName: "textbox", NamespaceUri: vmlNamespace} ||
                textBox.Parent is not {LocalName: "shape" or "rect" or "roundrect" or "oval", NamespaceUri: vmlNamespace} shape ||
                !ReferenceEquals(textBox.Ancestors<OoxmlRun>().FirstOrDefault(), run) ||
                textBox.Ancestors<Drawing>().Any() ||
                HasDrawingAlternative(textBox, run))
            {
                continue;
            }

            if (ParseVmlTextBox(shape, textBox, mainPart) is { } element)
            {
                (result ??= []).Add(element);
            }
        }

        return result ?? [];
    }

    static bool HasDrawingAlternative(OpenXmlElement element, OoxmlRun run) =>
        element.Ancestors()
            .TakeWhile(_ => !ReferenceEquals(_, run))
            .Any(_ => _.LocalName == "AlternateContent" && _.Descendants<Drawing>().Any());

    FloatingTextBoxElement? ParseVmlTextBox(OpenXmlElement shape, OpenXmlElement textBox, MainDocumentPart mainPart)
    {
        var txbxContent = textBox.GetFirstChild<TextBoxContent>();
        if (txbxContent == null ||
            !txbxContent.Descendants<Text>().Any(static _ => !string.IsNullOrWhiteSpace(_.Text)))
        {
            return null;
        }

        var content = new List<DocumentElement>();
        foreach (var element in txbxContent.ChildElements)
        {
            if (element is Paragraph paragraph)
            {
                content.AddRange(ParseParagraph(paragraph, mainPart));
            }
            else if (element is Table table &&
                     ParseTable(table, mainPart) is { } parsedTable)
            {
                content.Add(parsedTable);
            }
        }

        if (content.Count == 0)
        {
            return null;
        }

        // The box in its outermost group's frame: a shape in a v:group is sized and placed in the group's
        // coordinate space (coordorigin, coordsize), which maps onto the group's own box.
        var style = OlePreviewParser.Style(shape.AttributeValue("style"));
        var placed = shape;
        double x, y, width, height;
        if (shape.Parent is {LocalName: "group", NamespaceUri: vmlNamespace})
        {
            (x, y, width, height) = (Number(style, "left"), Number(style, "top"), Number(style, "width"), Number(style, "height"));
            for (var group = shape.Parent; group is {LocalName: "group", NamespaceUri: vmlNamespace}; group = group.Parent)
            {
                var groupStyle = OlePreviewParser.Style(group.AttributeValue("style"));
                var (originX, originY) = Pair(group.AttributeValue("coordorigin"), 0);
                var (sizeX, sizeY) = Pair(group.AttributeValue("coordsize"), 1000);
                var outer = group.Parent is {LocalName: "group", NamespaceUri: vmlNamespace};
                var groupWidth = outer ? Number(groupStyle, "width") : OlePreviewParser.Length(groupStyle, "width") ?? 0;
                var groupHeight = outer ? Number(groupStyle, "height") : OlePreviewParser.Length(groupStyle, "height") ?? 0;
                var groupLeft = outer ? Number(groupStyle, "left") : 0;
                var groupTop = outer ? Number(groupStyle, "top") : 0;
                var scaleX = sizeX == 0 ? 0 : groupWidth / sizeX;
                var scaleY = sizeY == 0 ? 0 : groupHeight / sizeY;
                (x, y, width, height) = (groupLeft + (x - originX) * scaleX, groupTop + (y - originY) * scaleY, width * scaleX, height * scaleY);
                placed = group;
                style = groupStyle;
            }
        }
        else
        {
            (x, y) = (0, 0);
            width = OlePreviewParser.Length(style, "width") ?? 0;
            height = OlePreviewParser.Length(style, "height") ?? 0;
        }

        if (width <= 0 ||
            height <= 0)
        {
            return null;
        }

        var textBoxStyle = OlePreviewParser.Style(textBox.AttributeValue("style"));
        var stroked = shape.AttributeValue("stroked") is not ("f" or "false") &&
                      shape.Elements().FirstOrDefault(_ => _ is {LocalName: "stroke", NamespaceUri: vmlNamespace})?.AttributeValue("on") is not ("f" or "false");
        var strokeColor = shape.AttributeValue("strokecolor")?.Split(' ', StringSplitOptions.RemoveEmptyEntries).FirstOrDefault() ?? "black";
        var strokeWeight = OlePreviewParser.Length(new(StringComparer.Ordinal) {["w"] = shape.AttributeValue("strokeweight") ?? "0.75pt"}, "w") ?? 0.75;

        // Not absolutely positioned, the box stands in the line as an inline DrawingML box does: at its
        // paragraph, in the column, with the text after it below it.
        var floating = OlePreviewParser.Style(placed.AttributeValue("style")).GetValueOrDefault("position") == "absolute"
            ? OlePreviewParser.Float(placed, style, width, height, anchorAlignmentPage)
            : null;
        return new()
        {
            Content = content,
            FitsText = true,
            WidthPoints = width,
            HeightPoints = height,
            HorizontalPositionPoints = (floating?.HorizontalPositionPoints ?? 0) + x,
            VerticalPositionPoints = (floating?.VerticalPositionPoints ?? 0) + y,
            HorizontalAnchor = floating?.HorizontalAnchor ?? HorizontalAnchor.Column,
            VerticalAnchor = floating?.VerticalAnchor ?? VerticalAnchor.Paragraph,
            WrapType = floating?.WrapType ?? WrapType.TopAndBottom,
            WrapTextSide = floating?.WrapTextSide ?? WrapTextSide.BothSides,
            WrapDistanceLeftPoints = floating?.WrapDistanceLeftPoints ?? 0,
            WrapDistanceTopPoints = floating?.WrapDistanceTopPoints ?? 0,
            WrapDistanceRightPoints = floating?.WrapDistanceRightPoints ?? 0,
            WrapDistanceBottomPoints = floating?.WrapDistanceBottomPoints ?? 0,
            BehindText = floating?.BehindText ?? false,
            RelativeHeight = floating?.RelativeHeight ?? 0,
            BackgroundColorHex = OlePreviewParser.Fill(shape),
            LineColorHex = stroked ? HtmlParser.NormalizeColor(strokeColor) : null,
            LineWidthPoints = stroked ? strokeWeight : 0,
            Insets = VmlInsets(textBox.AttributeValue("inset")),
            VerticalAlignment = textBoxStyle.GetValueOrDefault("v-text-anchor") switch
            {
                "middle" or "middle-center" => CellVerticalAlignment.Center,
                "bottom" or "bottom-center" => CellVerticalAlignment.Bottom,
                _ => CellVerticalAlignment.Top
            }
        };

        // A length in a group's coordinate space: a bare number.
        static double Number(Dictionary<string, string> style, string name) =>
            style.TryGetValue(name, out var value) &&
            double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out var number)
                ? number
                : 0;

        static (double, double) Pair(string? value, double fallback)
        {
            var parts = (value ?? "").Split(',');
            return (Parse(parts.ElementAtOrDefault(0)), Parse(parts.ElementAtOrDefault(1)));

            double Parse(string? part) =>
                double.TryParse(part, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? number : fallback;
        }
    }

    // v:textbox's inset: left, top, right, bottom as CSS lengths, an empty or missing one taking VML's
    // default (0.1in at the sides, 0.05in top and bottom, as DrawingML's).
    static WordArtInsets VmlInsets(string? inset)
    {
        var defaults = WordArtInsets.Default;
        var parts = (inset ?? "").Split(',');
        return new(Part(0, defaults.Left), Part(1, defaults.Top), Part(2, defaults.Right), Part(3, defaults.Bottom));

        double Part(int index, double fallback) =>
            parts.ElementAtOrDefault(index) is {Length: > 0} part
                ? OlePreviewParser.Length(new(StringComparer.Ordinal) {["v"] = part.Trim()}, "v") ?? fallback
                : fallback;
    }
}
