/// <summary>
/// What coauthoring pays to find what an edit changed (<see cref="DocumentPatch.Diff"/>): against the way
/// it was found before, with every entry of both packages inflated and compared. The documents are one
/// that is nearly all pictures, an ordinary long one, and one that is nearly all body, where there is
/// least to save.
/// </summary>
[MemoryDiagnoser]
public class DiffBenchmarks
{
    static readonly string inputsDir = Path.GetFullPath(Path.Combine(ProjectFiles.SolutionDirectory, "Tests", "Inputs", "word"));

    [Params("newsletter", "business-plan", "long-tables")]
    public string Document { get; set; } = "";

    byte[] from = [];
    byte[] to = [];

    [GlobalSetup]
    public void Setup()
    {
        var original = Document switch
        {
            "newsletter" => File.ReadAllBytes(Path.Combine(inputsDir, "newsletters", "03", "input.docx")),
            "business-plan" => File.ReadAllBytes(Path.Combine(inputsDir, "business-plans", "12", "input.docx")),
            _ => LongDocuments.Tables(150, 50)
        };

        // One edit after another, as the editor makes them: the parts an edit writes back are the SDK's in both.
        from = Typed(original);
        to = Typed(from);
    }

    static byte[] Typed(byte[] docx)
    {
        var target = DocumentOutline.Read(docx).Paragraphs.First(_ => _.Part == ReviewPart.Body && _.Units.Any(unit => unit is {Editable: true, Text.Length: > 0}));
        var items = target.Units.Select((unit, index) => new NewItem(index, unit.Editable ? unit.Text + "x" : null)).ToList();
        using var capture = DocumentReading.Capture();
        return DocumentEditor.Rewrite(docx, target.Ordinal, [new(items)], new("Ann", DateTimeOffset.UnixEpoch, Track: false)).Document;
    }

    [Benchmark(Baseline = true)]
    public int EveryEntryInflated()
    {
        var before = PackageEntries.Read(from);
        return PackageEntries.Read(to).Count(_ => !before.TryGetValue(_.Key, out var old) || !old.AsSpan().SequenceEqual(_.Value));
    }

    [Benchmark]
    public int ByTheDirectories() =>
        DocumentPatch.Diff(from, to).Changed.Count;
}
