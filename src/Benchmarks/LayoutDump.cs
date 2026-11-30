using System.Collections;
using System.Globalization;
using System.Reflection;
using System.Runtime.CompilerServices;
using System.Security.Cryptography;

/// <summary>
/// Every corpus document laid out and written down, for telling whether a change to the layout moved
/// anything: run <c>dotnet run -c Release -- dump before.txt</c> on a build without the change, again on
/// one with it, and compare the two files. They are the same or the change moved something, and the
/// lines that differ say in which document and on which page.
///
/// A line to a page of the document's laid-out tree, hashing every placed item's kind and every number
/// of it in full (a row's height out by a ten-thousandth of a point is another hash); a line to a
/// page as the viewer has it, hashing its size, its text layer and its floating pictures; and a line
/// for where a Word document's paragraphs are, for editing. The viewer's
/// reading is made twice, in one go and left at every place the work can be left (<see cref="Pacer"/>),
/// and a document whose two readings differ is named and counted in the exit code.
///
/// Not a test: the suite's own snapshots compare what is drawn. This compares what is laid out, between
/// two builds, in a couple of minutes and on any machine.
/// </summary>
static class LayoutDump
{
    static readonly string inputs = Path.GetFullPath(Path.Combine(ProjectFiles.SolutionDirectory, "Tests", "Inputs"));
    static readonly string fontDirectory = Path.GetFullPath(Path.Combine(ProjectFiles.SolutionDirectory, "Fonts"));
    static readonly ImageExportOptions options = ConversionService.ImageOptions(96, fontDirectory);
    static readonly Dictionary<Type, PropertyInfo[]> properties = [];

    // How much was written down to be hashed: said at the end, since two files that agree say nothing
    // of how much they agree about.
    static long described;

    public static int Run(string output)
    {
        var lines = new List<string>();
        var differing = 0;
        var files = Directory.EnumerateFiles(inputs, "input.*", SearchOption.AllDirectories)
            .Where(_ => ConversionService.Detect(_) != null)
            .Order(StringComparer.Ordinal);
        foreach (var file in files)
        {
            var name = Path.GetRelativePath(inputs, Path.GetDirectoryName(file)!).Replace('\\', '/');
            var format = ConversionService.Detect(file)!.Format;
            var bytes = File.ReadAllBytes(file);
            try
            {
                lines.AddRange(Tree(bytes, format).Select((hash, page) => $"{name} tree#{page + 1} {hash}"));
                var atOnce = Viewed(bytes, format, Pacer.None);
                lines.AddRange(atOnce.Select(_ => $"{name} {_}"));

                // Left at every step, and really left: the work comes back on whatever thread is free.
                var inTurns = Viewed(bytes, format, new(TimeSpan.Zero, async () => await Task.Yield()));
                if (!atOnce.SequenceEqual(inTurns))
                {
                    differing++;
                    lines.Add($"{name} differs when left at every step");
                    Console.Error.WriteLine($"{name}: differs when left at every step");
                }
            }
            catch (Exception exception)
            {
                lines.Add($"{name} failed: {exception.GetType().Name}: {exception.Message.Split('\n')[0].Trim()}");
            }
        }

        File.WriteAllLines(output, lines);
        Console.WriteLine($"{lines.Count} lines written to {output}, hashing {described:N0} characters of layout; {differing} documents differ when left at every step.");
        return differing;
    }

    // The laid-out tree, a hash to a page: the layout as every converter runs it, before a backend has
    // its say.
    static List<string> Tree(byte[] bytes, InputFormat format)
    {
        using var stream = new MemoryStream(bytes);
        var document = format switch
        {
            InputFormat.Docx => DocumentConverter.Parse(stream, options.DefaultFont, options.UseLetterPageSize, captureSources: true, options.Culture),
            InputFormat.Xlsx => ExcelConverter.Parse(stream, options),
            InputFormat.Pptx => PowerPointConverter.Parse(stream, options.DefaultFont, options.Culture),
            _ => throw new ArgumentOutOfRangeException(nameof(format), format, "Unknown input format.")
        };
        using var resolver = LayoutFonts.CreateResolver(options.FontDirectory, options.FontFallback);
        var measurer = new CanonicalParagraphMeasurer(LayoutFonts.ToDelegate(resolver), options.FontWidthScale, document.Compatibility, LayoutFonts.Covers(resolver));
        var pages = new List<string>();
        foreach (var page in EditBenchmarks.LayOut(measurer, document).Pages)
        {
            var text = new StringBuilder();
            Describe(text, page.Items);
            pages.Add(Hash(text));
        }

        return pages;
    }

    // The document as the viewer opens it, a line to a page and one for its edit boxes.
    static List<string> Viewed(byte[] bytes, InputFormat format, Pacer pacer)
    {
        using var document = PagedDocument.OpenAsync(bytes, format, fontDirectory, true, pacer).GetAwaiter().GetResult();
        document.TraceAsync(pacer).GetAwaiter().GetResult();
        var outline = Outline(bytes, format);
        var lines = new List<string>();
        for (var page = 0; page < document.PageCount; page++)
        {
            var text = new StringBuilder();
            text.Append(Number(document.WidthPoints(page))).Append('x').Append(Number(document.HeightPoints(page))).Append('\n');
            text.Append(document.TextLayer(page).Json).Append('\n');
            foreach (var picture in document.Pictures(page, outline))
            {
                text.Append($"{Number(picture.X)},{Number(picture.Y)},{Number(picture.Width)},{Number(picture.Height)},{picture.Paragraph},{picture.Offset},{picture.Behind};");
            }

            lines.Add($"page#{page + 1} {Hash(text)}");
        }

        if (outline.Paragraphs.Count > 0)
        {
            var boxes = document.EditsAsync(outline, pacer).GetAwaiter().GetResult().LineBoxes();
            lines.Add($"boxes {Hash(new StringBuilder().AppendJoin(',', boxes.Select(Number)))}");
        }

        return lines;
    }

    static DocumentOutline Outline(byte[] bytes, InputFormat format)
    {
        if (format != InputFormat.Docx)
        {
            return DocumentOutline.Empty;
        }

        try
        {
            return DocumentOutline.Read(bytes);
        }
        catch (Exception)
        {
            // A document that cannot be read for editing is still one that is laid out.
            return DocumentOutline.Empty;
        }
    }

    // A placed item as its kind and everything it says of itself that is a number, a text or more placed
    // items. What it points back to in the document (its paragraph, a run's properties) is named and no
    // more: that is the document's, and the same in both builds.
    static void Describe(StringBuilder to, object? value)
    {
        switch (value)
        {
            case null:
                to.Append('-');
                break;
            case float number:
                to.Append(number.ToString("R", CultureInfo.InvariantCulture));
                break;
            case double number:
                to.Append(Number(number));
                break;
            case string text:
                to.Append('"').Append(text).Append('"');
                break;
            case bool or int or long or Enum:
                to.Append(value);
                break;
            case byte[] data:
                to.Append("bytes:").Append(data.Length);
                break;
            case ITuple tuple:
                to.Append('(');
                for (var index = 0; index < tuple.Length; index++)
                {
                    Describe(to, tuple[index]);
                    to.Append(',');
                }

                to.Append(')');
                break;
            case IEnumerable items:
                to.Append('[');
                foreach (var item in items)
                {
                    Describe(to, item);
                    to.Append(';');
                }

                to.Append(']');
                break;
            default:
                var type = value.GetType();
                to.Append(type.Name);
                if (!type.Name.StartsWith("Placed", StringComparison.Ordinal))
                {
                    break;
                }

                to.Append('{');
                foreach (var property in Properties(type))
                {
                    to.Append(property.Name).Append('=');
                    Describe(to, property.GetValue(value));
                    to.Append(' ');
                }

                to.Append('}');
                break;
        }
    }

    static PropertyInfo[] Properties(Type type)
    {
        if (!properties.TryGetValue(type, out var found))
        {
            properties[type] = found = type.GetProperties(BindingFlags.Public | BindingFlags.Instance)
                .Where(_ => _.GetIndexParameters().Length == 0)
                .OrderBy(_ => _.Name, StringComparer.Ordinal)
                .ToArray();
        }

        return found;
    }

    static string Number(double value) =>
        value.ToString("R", CultureInfo.InvariantCulture);

    static string Hash(StringBuilder text)
    {
        described += text.Length;
        return Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(text.ToString())), 0, 8);
    }
}
