/// <summary>
/// A zip read by its central directory, without inflating anything: each entry's name, its content's
/// CRC and length, and its deflated bytes where they lie. What differs between two versions of a package
/// is told by their directories, and only that has to be inflated (<see cref="DocumentPatch"/>).
///
/// Only a plain zip is read: no Zip64, no encryption, stored or deflated entries, each name once. For
/// any other <see cref="Read"/> is null, and the caller goes the long way round.
/// </summary>
sealed class RawZip
{
    const uint endOfCentralDirectory = 0x06054b50;
    const uint centralHeader = 0x02014b50;
    const uint localHeader = 0x04034b50;

    // Encrypted (0), strongly encrypted (6), or with its directory masked (13).
    const ushort unreadable = 0b0010_0000_0100_0001;

    const ushort stored = 0;
    const ushort deflated = 8;

    /// <summary>An entry: its content's CRC and length, and its bytes as the zip holds them.</summary>
    public sealed record Entry(string Name, ushort Method, uint Crc, uint Length, ReadOnlyMemory<byte> Data);

    RawZip(OrderedDictionary<string, Entry> entries) =>
        Entries = entries;

    public OrderedDictionary<string, Entry> Entries { get; }

    public static RawZip? Read(byte[] bytes)
    {
        var zip = bytes.AsSpan();
        var end = FindEnd(zip);
        if (end < 0)
        {
            return null;
        }

        var count = U16(zip, end + 10);
        var offset = U32(zip, end + 16);
        if (count == ushort.MaxValue ||
            U16(zip, end + 8) != count)
        {
            return null;
        }

        var entries = new OrderedDictionary<string, Entry>(StringComparer.Ordinal);
        long at = offset;
        for (var index = 0; index < count; index++)
        {
            if (at + 46 > end ||
                U32(zip, (int) at) != centralHeader)
            {
                return null;
            }

            var record = (int) at;
            var flags = U16(zip, record + 8);
            var method = U16(zip, record + 10);
            var crc = U32(zip, record + 16);
            var size = U32(zip, record + 20);
            var length = U32(zip, record + 24);
            var nameLength = U16(zip, record + 28);
            long local = U32(zip, record + 42);
            at += 46 + nameLength + U16(zip, record + 30) + U16(zip, record + 32);
            if ((flags & unreadable) != 0 ||
                method is not (stored or deflated) ||
                at > end ||
                local + 30 > zip.Length ||
                U32(zip, (int) local) != localHeader)
            {
                return null;
            }

            var data = local + 30 + U16(zip, (int) local + 26) + U16(zip, (int) local + 28);
            if (data + size > zip.Length)
            {
                return null;
            }

            var name = Encoding.UTF8.GetString(zip.Slice(record + 46, nameLength));

            // Two names that differ only in case are two entries and one part.
            if (entries.Keys.Any(_ => string.Equals(_, name, StringComparison.OrdinalIgnoreCase)))
            {
                return null;
            }

            entries[name] = new(name, method, crc, length, bytes.AsMemory((int) data, (int) size));
        }

        return new(entries);
    }

    /// <summary>
    /// Whether two entries hold the same. Different CRCs or lengths settle it one way and the same bytes,
    /// as an entry copied from one file to the next has, the other. Where neither does they are inflated
    /// and compared: a CRC alone would now and then take a change for none.
    /// </summary>
    public static bool Same(Entry first, Entry second) =>
        first.Crc == second.Crc &&
        first.Length == second.Length &&
        ((first.Method == second.Method && first.Data.Span.SequenceEqual(second.Data.Span)) ||
         Content(first).AsSpan().SequenceEqual(Content(second)));

    /// <summary>An entry's content.</summary>
    public static byte[] Content(Entry entry)
    {
        if (entry.Method == stored)
        {
            return entry.Data.ToArray();
        }

        var content = new byte[entry.Length];
        using var inflate = new DeflateStream(new MemoryStream(entry.Data.ToArray(), writable: false), CompressionMode.Decompress);
        inflate.ReadExactly(content);
        return content;
    }

    // The record sits at the end, after a comment of up to 64KB.
    static int FindEnd(ReadOnlySpan<byte> zip)
    {
        var last = zip.Length - 22;
        for (var at = last; at >= Math.Max(0, last - ushort.MaxValue); at--)
        {
            if (U32(zip, at) == endOfCentralDirectory)
            {
                return at;
            }
        }

        return -1;
    }

    static ushort U16(ReadOnlySpan<byte> zip, int at) =>
        BinaryPrimitives.ReadUInt16LittleEndian(zip[at..]);

    static uint U32(ReadOnlySpan<byte> zip, int at) =>
        BinaryPrimitives.ReadUInt32LittleEndian(zip[at..]);
}
