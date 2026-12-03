// What differs between two versions of a package is read off their zip directories (RawZip).

public class RawZipTests
{
    static byte[] Zip(CompressionLevel level, params (string Name, byte[] Content)[] entries)
    {
        using var stream = new MemoryStream();
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Create, true))
        {
            foreach (var (name, content) in entries)
            {
                using var entry = zip.CreateEntry(name, level).Open();
                entry.Write(content);
            }
        }

        return stream.ToArray();
    }

    [Test]
    public async Task WhatIsNotAPlainZip_IsNotRead()
    {
        await Assert.That(RawZip.Read([])).IsNull();
        await Assert.That(RawZip.Read(new byte[100])).IsNull();
        await Assert.That(RawZip.Read(Zip(CompressionLevel.Fastest, ("a", [1])))).IsNotNull();
        await Assert.That(RawZip.Read(Zip(CompressionLevel.Fastest, ("a", [1]), ("A", [2])))).IsNull();
    }

    // Every corpus document reads by its directory as it does through the runtime's own reader.
    [Test]
    [MethodDataSource(typeof(EditCorpusTests), nameof(EditCorpusTests.Documents))]
    public async Task EveryDocument_ReadsTheSame(string scenario)
    {
        var docx = await File.ReadAllBytesAsync(Path.Combine(ScenarioInputs.Root(ScenarioFormat.Word), scenario, "input.docx"));
        if (RawZip.Read(docx) is not { } zip)
        {
            return;
        }

        var expected = PackageEntries.Read(docx);
        await Assert.That(zip.Entries.Keys.Where(_ => !_.EndsWith('/')).SequenceEqual(expected.Keys)).IsTrue();
        foreach (var (name, content) in expected)
        {
            await Assert.That(RawZip.Content(zip.Entries[name]).AsSpan().SequenceEqual(content)).IsTrue();
        }
    }

    // Content of one length and one CRC is not for that the same.
    [Test]
    public async Task AnEntry_IsNotTheSame_ByItsCrcAlone()
    {
        var first = new RawZip.Entry("a", 0, 7, 2, new byte[]
        {
            1,
            2
        });
        await Assert.That(RawZip.Same(first, first with
        {
            Data = new byte[]
            {
                1,
                3
            }
        })).IsFalse();
        await Assert.That(RawZip.Same(first, first with
        {
            Data = new byte[]
            {
                1,
                2
            }
        })).IsTrue();
        await Assert.That(RawZip.Same(first, first with
        {
            Crc = 8
        })).IsFalse();
    }

    // Compressed otherwise, the same content is the same entry.
    [Test]
    public async Task ADiff_IsOfWhatTheEntriesHold()
    {
        var from = Zip(CompressionLevel.Fastest, ("a", [1, 2]), ("b", [3]), ("gone", [9]), ("folder/", []));
        var to = Zip(CompressionLevel.NoCompression, ("a", [1, 2]), ("b", [4]), ("new", [5]), ("other/", []));

        var patch = DocumentPatch.Diff(from, to);
        await Assert.That(string.Join(' ', patch.Changed.Select(_ => $"{_.Key}={_.Value[0]}"))).IsEqualTo("b=4 new=5");
        await Assert.That(string.Join(' ', patch.Removed)).IsEqualTo("gone");
    }
}
