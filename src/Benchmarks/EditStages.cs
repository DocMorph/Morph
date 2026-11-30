using System.Globalization;

/// <summary>
/// The stages of <see cref="EditBenchmarks"/> timed by a stopwatch (run with
/// <c>dotnet run -c Release -- stages</c>, or <c>-- stages long-text long-table</c> for those documents):
/// where an edit's time goes on the long documents, read in a few minutes where BenchmarkDotNet's own
/// run of them takes an hour. Coarse: each stage's best run once it has stopped getting faster, on
/// whatever else the machine is doing, and of this runtime rather than the browser's, which compiles
/// far less well, so the stages need not stand in the same proportion there. For a figure to quote,
/// run the benchmark; for the browser's, Morph.Web.Tests' Benchmark_Editor.
///
/// Two runs minutes apart have differed two- and threefold with nothing changed, so only runs made back
/// to back compare: to compare two builds, keep a copy of the one's <c>bin/Release/net11.0</c> and run
/// its <c>Benchmarks.dll</c> beside the other's. Switching tiered compilation off
/// (<c>DOTNET_TieredCompilation=0</c>) does not steady it: every stage ran four to six times slower,
/// the runtime's best code being what its tiers arrive at.
/// </summary>
static class EditStages
{
    static readonly string[] longDocuments = ["long-text", "long-tables", "long-table", "long-contents"];

    public static void Run(string[] named)
    {
        var documents = named.Length == 0 ? longDocuments : named;
        var stages = new List<string>();
        var pages = new List<int>();
        var times = new Dictionary<string, List<double>>();
        foreach (var document in documents)
        {
            var benchmarks = new EditBenchmarks
            {
                Document = document
            };
            benchmarks.Setup();
            try
            {
                pages.Add(benchmarks.Pages);
                Time("Edit and save", () => benchmarks.RewriteCaptured());
                Time("Parse", () => benchmarks.Parse());
                Time("Layout", () => benchmarks.Layout());
                Time("Placing (a layout with the lines kept)", () => benchmarks.Placing());
                Time("Parse and layout of an edit, remembering", () => benchmarks.Remembered());
                Time("Open (parse and layout)", () => benchmarks.Open());
                Time("Open and every text layer", () => benchmarks.TextLayers());
                Time("Review and outline", () => benchmarks.ReviewAndOutline());
                Time("Edit map", () => benchmarks.EditMap());
                Time("Pictures", () => benchmarks.Pictures());
                Time("Round trip", () => benchmarks.RoundTrip());
            }
            finally
            {
                benchmarks.Cleanup();
            }

            Console.Error.WriteLine($"{document}: done");
        }

        Console.WriteLine($"| Stage, ms | {string.Join(" | ", documents)} |");
        Console.WriteLine($"| --- | {string.Join(" | ", documents.Select(_ => "---:"))} |");
        Console.WriteLine($"| Pages | {string.Join(" | ", pages)} |");
        foreach (var stage in stages)
        {
            Console.WriteLine($"| {stage} | {string.Join(" | ", times[stage].Select(_ => _.ToString("0.0", CultureInfo.InvariantCulture)))} |");
        }

        // The runtime compiles a method better the more it has run, in the background and in its own
        // time, and a stage's first runs are of code half way there: with one run to warm up, a stage
        // timed after another came out faster than the one it includes. So a stage is run six times
        // at the least, and on until three runs in a row are none of them a twentieth better than the
        // best before them, or fifteen runs.
        void Time(string stage, Action run)
        {
            var best = double.MaxValue;
            var settled = 0;
            for (var round = 0; round < 15 && (round < 6 || settled < 3); round++)
            {
                var watch = Stopwatch.StartNew();
                run();
                var elapsed = watch.Elapsed.TotalMilliseconds;
                if (elapsed < best * 0.95)
                {
                    settled = 0;
                }
                else
                {
                    settled++;
                }

                best = Math.Min(best, elapsed);
            }

            if (!times.TryGetValue(stage, out var column))
            {
                stages.Add(stage);
                times[stage] = column = [];
            }

            column.Add(best);
        }
    }
}
