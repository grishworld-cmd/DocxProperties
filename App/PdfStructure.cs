using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;

namespace DocxProperties;

/// <summary>Resolves the effective PDF revision using its cross-reference chain and compressed objects.</summary>
internal sealed class PdfStructure
{
    internal const int MaxObjectNumber = 1_000_000;
    private const int MaxDecodedStream = 64 * 1024 * 1024;
    private const int MaxDecodedTotal = 256 * 1024 * 1024;
    private readonly byte[] bytes;
    private readonly Dictionary<int, Locator> index = new();
    private readonly Dictionary<int, PdfValue> objects = new();
    private readonly Dictionary<int, PackedObjects> packed = new();
    private readonly HashSet<int> active = new();
    private int decodedTotal;

    private readonly record struct Locator(int Kind, int OffsetOrStream, int GenerationOrIndex);
    private sealed record PackedObjects(byte[] Bytes, int[] Numbers, int[] Offsets);

    internal string Header { get; }
    internal PdfReference Root { get; }

    /// <summary>Reads current cross references without inspecting ordinary page streams.</summary>
    internal PdfStructure(byte[] bytes)
    {
        this.bytes = bytes;
        Header = ReadHeader();
        Root = ReadIndex();
    }

    /// <summary>Returns the current value of a reference or null for an undefined or freed object.</summary>
    internal PdfValue? Resolve(PdfReference reference)
    {
        if (!index.TryGetValue(reference.Number, out Locator entry) || entry.Kind == 0)
            return null;
        int generation = entry.Kind == 1 ? entry.GenerationOrIndex : 0;
        if (reference.Generation != generation)
            return null;
        if (objects.TryGetValue(reference.Number, out PdfValue? current))
            return current;
        if (!active.Add(reference.Number) || active.Count > 128)
            throw PdfSyntax.Invalid();
        try
        {
            PdfValue value = entry.Kind == 1
                ? ReadIndirect(entry.OffsetOrStream, reference, true)
                : ReadPacked(reference.Number, entry);
            objects.Add(reference.Number, value);
            return value;
        }
        finally
        {
            active.Remove(reference.Number);
        }
    }

    private string ReadHeader()
    {
        int limit = Math.Min(bytes.Length - 8, 1024);
        for (int i = 0; i <= limit; i++)
        {
            if (bytes[i] != '%' || bytes[i + 1] != 'P' || bytes[i + 2] != 'D' || bytes[i + 3] != 'F'
                || bytes[i + 4] != '-' || (bytes[i + 5] != '1' && bytes[i + 5] != '2')
                || bytes[i + 6] != '.' || bytes[i + 7] < '0' || bytes[i + 7] > '9')
                continue;
            return PdfSyntax.BytesEncoding.GetString(bytes, i, 8);
        }
        throw PdfSyntax.Invalid();
    }

    private int FindStart()
    {
        byte[] keyword = { (byte)'s', (byte)'t', (byte)'a', (byte)'r', (byte)'t', (byte)'x', (byte)'r', (byte)'e', (byte)'f' };
        for (int i = bytes.Length - keyword.Length; i >= Math.Max(0, bytes.Length - 1024 * 1024); i--)
        {
            if (bytes[i] != keyword[0])
                continue;
            bool match = true;
            for (int j = 1; j < keyword.Length && match; j++)
                match = keyword[j] == bytes[i + j];
            if (!match)
                continue;
            var reader = new PdfSyntax(bytes, i);
            reader.Expect("startxref");
            int offset = reader.Integer();
            int marker = reader.Position;
            while (marker < bytes.Length && PdfSyntax.IsSpace(bytes[marker]))
                marker++;
            if (offset < 0 || offset >= i || marker > bytes.Length - 5
                || PdfSyntax.BytesEncoding.GetString(bytes, marker, 5) != "%%EOF")
                throw PdfSyntax.Invalid();
            return offset;
        }
        throw PdfSyntax.Invalid();
    }

    private PdfReference ReadIndex()
    {
        var offsets = new HashSet<int>();
        PdfReference? root = null;
        int? offset = FindStart();
        while (offset.HasValue)
        {
            if (!offsets.Add(offset.Value) || offsets.Count > 4096)
                throw PdfSyntax.Invalid();
            var reader = new PdfSyntax(bytes, offset.Value);
            var section = new Dictionary<int, Locator>();
            PdfDictionary trailer;
            if (reader.Take("xref"))
            {
                trailer = ReadTable(reader, section);
                if (trailer.Get("XRefStm") is PdfValue hybrid)
                    ReadCrossReference(PdfSyntax.Integer(hybrid), section, true);
            }
            else
            {
                trailer = ReadCrossReference(offset.Value, section, false);
            }

            RejectEncryption(trailer);
            if (root is null && trailer.Get("Root") is PdfValue catalog)
                root = catalog as PdfReference ?? throw PdfSyntax.Invalid();
            foreach (var pair in section)
            {
                // A free entry masks the older revision just like an in-use entry.
                if (!index.ContainsKey(pair.Key))
                    index.Add(pair.Key, pair.Value);
            }
            offset = trailer.Get("Prev") is PdfValue previous ? PdfSyntax.Integer(previous) : (int?)null;
        }
        return root ?? throw PdfSyntax.Invalid();
    }

    private static PdfDictionary ReadTable(PdfSyntax reader, Dictionary<int, Locator> section)
    {
        while (!reader.Take("trailer"))
        {
            int first = reader.Integer();
            int count = reader.Integer();
            ValidateRange(first, count);
            for (int i = 0; i < count; i++)
            {
                int location = reader.Integer();
                int generation = reader.Integer();
                string status = reader.Word();
                if (location < 0 || generation < 0 || generation > 65535 || (status != "f" && status != "n"))
                    throw PdfSyntax.Invalid();
                section[first + i] = new Locator(status == "n" ? 1 : 0, location, generation);
            }
        }
        return reader.Value() as PdfDictionary ?? throw PdfSyntax.Invalid();
    }

    private PdfDictionary ReadCrossReference(int offset, Dictionary<int, Locator> section, bool hybrid)
    {
        if (ReadIndirect(offset, null, false) is not PdfStream stream || !stream.Properties.IsName("Type", "XRef"))
            throw PdfSyntax.Invalid();
        PdfDictionary dict = stream.Properties;
        RejectEncryption(dict);
        int[] widths = ReadIntegers(dict.Get("W"));
        if (widths.Length != 3)
            throw PdfSyntax.Invalid();
        int rowWidth = 0;
        foreach (int width in widths)
        {
            if (width < 0 || width > 8)
                throw PdfSyntax.Invalid();
            rowWidth += width;
        }
        if (rowWidth == 0)
            throw PdfSyntax.Invalid();

        int size = PdfSyntax.Integer(dict.Get("Size"));
        ValidateRange(0, size);
        int[] ranges = dict.Get("Index") is PdfArray listed ? ReadIntegers(listed) : new[] { 0, size };
        if (ranges.Length % 2 != 0)
            throw PdfSyntax.Invalid();
        byte[] rows = Decode(stream);
        int cursor = 0;

        for (int range = 0; range < ranges.Length; range += 2)
        {
            int first = ranges[range];
            int count = ranges[range + 1];
            ValidateRange(first, count);
            if (count > (rows.Length - cursor) / rowWidth)
                throw PdfSyntax.Invalid();
            for (int i = 0; i < count; i++)
            {
                ulong type = widths[0] == 0 ? 1 : ReadUnsigned(rows, ref cursor, widths[0]);
                ulong location = ReadUnsigned(rows, ref cursor, widths[1]);
                ulong auxiliary = ReadUnsigned(rows, ref cursor, widths[2]);
                int number = first + i;
                if (hybrid && section.TryGetValue(number, out Locator existing) && existing.Kind != 0)
                    continue;
                if (type > 2)
                {
                    section[number] = new Locator(0, 0, 0);
                    continue;
                }
                if (location > int.MaxValue || auxiliary > int.MaxValue || (type == 1 && auxiliary > 65535))
                    throw PdfSyntax.Invalid();
                section[number] = new Locator((int)type, (int)location, (int)auxiliary);
            }
        }
        return dict;
    }

    private static void RejectEncryption(PdfDictionary trailer)
    {
        if (trailer.Get("Encrypt") is PdfValue encryption && encryption is not PdfAtom { Raw: "null" })
            throw new InvalidDataException("PDF 已加密，无法清除属性。");
    }

    private static void ValidateRange(int first, int count)
    {
        if (first < 0 || count < 0 || (long)first + count > MaxObjectNumber + 1L)
            throw PdfSyntax.Invalid();
    }

    private static int[] ReadIntegers(PdfValue? value)
    {
        if (value is not PdfArray array)
            throw PdfSyntax.Invalid();
        var result = new int[array.Values.Count];
        for (int i = 0; i < result.Length; i++)
            result[i] = PdfSyntax.Integer(array.Values[i]);
        return result;
    }

    private static ulong ReadUnsigned(byte[] source, ref int cursor, int width)
    {
        ulong result = 0;
        for (int i = 0; i < width; i++)
            result = result << 8 | source[cursor++];
        return result;
    }

    private PdfValue ReadIndirect(int offset, PdfReference? expected, bool followLength)
    {
        var reader = new PdfSyntax(bytes, offset);
        int number = reader.Integer();
        int generation = reader.Integer();
        if (number <= 0 || number > MaxObjectNumber || generation < 0 || generation > 65535
            || (expected is not null && (expected.Number != number || expected.Generation != generation)))
            throw PdfSyntax.Invalid();
        reader.Expect("obj");
        PdfValue value = reader.Value();
        if (value is PdfDictionary dict && reader.Take("stream"))
        {
            var length = dict.Get("Length");
            if (followLength && length is PdfReference reference)
                length = Resolve(reference);
            value = new PdfStream(dict, reader.StreamBytes(PdfSyntax.Integer(length)));
        }
        reader.Expect("endobj");
        return value;
    }

    private PdfValue ReadPacked(int number, Locator entry)
    {
        int streamNumber = entry.OffsetOrStream;
        if (!packed.TryGetValue(streamNumber, out PackedObjects? contents))
        {
            if (!index.TryGetValue(streamNumber, out Locator parent) || parent.Kind != 1
                || Resolve(new PdfReference(streamNumber, parent.GenerationOrIndex)) is not PdfStream stream
                || !stream.Properties.IsName("Type", "ObjStm"))
                throw PdfSyntax.Invalid();
            byte[] decoded = Decode(stream);
            int count = PdfSyntax.Integer(stream.Properties.Get("N"));
            int first = PdfSyntax.Integer(stream.Properties.Get("First"));
            if (count < 0 || count > MaxObjectNumber || first < 0 || first > decoded.Length || count > first / 3)
                throw PdfSyntax.Invalid();
            var reader = new PdfSyntax(decoded, 0, first);
            var ids = new int[count];
            var offsets = new int[count];
            for (int i = 0; i < count; i++)
            {
                ids[i] = reader.Integer();
                int relative = reader.Integer();
                if (ids[i] <= 0 || ids[i] > MaxObjectNumber || relative < 0 || relative >= decoded.Length - first
                    || (i != 0 && relative <= offsets[i - 1] - first))
                    throw PdfSyntax.Invalid();
                offsets[i] = first + relative;
            }
            contents = new PackedObjects(decoded, ids, offsets);
            packed.Add(streamNumber, contents);
        }
        int item = entry.GenerationOrIndex;
        if (item < 0 || item >= contents.Numbers.Length || contents.Numbers[item] != number)
            throw PdfSyntax.Invalid();
        int end = item + 1 == contents.Offsets.Length ? contents.Bytes.Length : contents.Offsets[item + 1];
        var parser = new PdfSyntax(contents.Bytes, contents.Offsets[item], end);
        PdfValue value = parser.Value();
        parser.Skip();
        if (parser.Position != end)
            throw PdfSyntax.Invalid();
        return value;
    }

    /// <summary>Decodes only the structure streams needed for parsing. Other streams are copied verbatim.</summary>
    private byte[] Decode(PdfStream stream)
    {
        PdfValue? filter = stream.Properties.Get("Filter");
        PdfValue? parameters = stream.Properties.Get("DecodeParms");
        if (filter is PdfArray filters && filters.Values.Count == 1)
        {
            filter = filters.Values[0];
            parameters = parameters is PdfArray options && options.Values.Count == 1 ? options.Values[0] : parameters;
        }
        if (parameters is PdfReference indirect)
            parameters = Resolve(indirect);
        int remaining = Math.Min(MaxDecodedStream, MaxDecodedTotal - decodedTotal);
        ArraySegment<byte> bytes = stream.Bytes;
        byte[] decoded;
        if (filter is null || filter is PdfAtom { Raw: "null" })
        {
            if (bytes.Count > remaining)
                throw PdfSyntax.Invalid();
            decoded = new byte[bytes.Count];
            Buffer.BlockCopy(bytes.Array!, bytes.Offset, decoded, 0, bytes.Count);
        }
        else if (filter is PdfAtom { Name: "FlateDecode" } or PdfAtom { Name: "Fl" })
        {
            decoded = Inflate(bytes, remaining);
            if (parameters is PdfDictionary settings)
                decoded = UndoPredictor(decoded, settings);
        }
        else if (filter is PdfAtom { Name: "ASCIIHexDecode" } or PdfAtom { Name: "AHx" })
        {
            decoded = DecodeHex(bytes, remaining);
        }
        else
        {
            throw new InvalidDataException("PDF 使用了工具尚不支持的结构压缩格式。");
        }
        decodedTotal += decoded.Length;
        return decoded;
    }

    private static byte[] Inflate(ArraySegment<byte> bytes, int limit)
    {
        // PDF Flate streams use the zlib envelope. .NET Framework exposes the raw deflate codec.
        if (bytes.Count < 6)
            throw PdfSyntax.Invalid();
        byte[] source = bytes.Array!;
        int offset = bytes.Offset;
        int header = source[offset] << 8 | source[offset + 1];
        if ((source[offset] & 15) != 8 || header % 31 != 0 || (source[offset + 1] & 32) != 0)
            throw PdfSyntax.Invalid();
        using var compressed = new MemoryStream(source, offset + 2, bytes.Count - 6, false);
        using var codec = new DeflateStream(compressed, CompressionMode.Decompress);
        using var output = new MemoryStream();
        var buffer = new byte[65536];
        int read;
        while ((read = codec.Read(buffer, 0, buffer.Length)) != 0)
        {
            if (read > limit - output.Length)
                throw PdfSyntax.Invalid();
            output.Write(buffer, 0, read);
        }
        byte[] decoded = output.ToArray();
        int checksumOffset = offset + bytes.Count - 4;
        uint checksum = (uint)ReadUnsigned(source, ref checksumOffset, 4);
        uint a = 1, b = 0;
        foreach (byte value in decoded)
        {
            a = (a + value) % 65521;
            b = (b + a) % 65521;
        }
        if (checksum != (b << 16 | a))
            throw PdfSyntax.Invalid();
        return decoded;
    }

    private static byte[] DecodeHex(ArraySegment<byte> bytes, int limit)
    {
        using var output = new MemoryStream();
        int first = -1;
        for (int i = bytes.Offset; i < bytes.Offset + bytes.Count; i++)
        {
            byte value = bytes.Array![i];
            if (value == '>')
                break;
            if (PdfSyntax.IsSpace(value))
                continue;
            if (!PdfSyntax.TryHex((char)value, out int next))
                throw PdfSyntax.Invalid();
            if (first < 0)
            {
                first = next;
                continue;
            }
            if (output.Length >= limit)
                throw PdfSyntax.Invalid();
            output.WriteByte((byte)(first * 16 + next));
            first = -1;
        }
        if (first >= 0)
        {
            if (output.Length >= limit)
                throw PdfSyntax.Invalid();
            output.WriteByte((byte)(first * 16));
        }
        return output.ToArray();
    }

    private static byte[] UndoPredictor(byte[] bytes, PdfDictionary settings)
    {
        int GetInt(string key, int value) => settings.Get(key) is PdfValue existing ? PdfSyntax.Integer(existing) : value;
        int predictor = GetInt("Predictor", 1);
        if (predictor == 1)
            return bytes;
        int columns = GetInt("Columns", 1);
        int colors = GetInt("Colors", 1);
        int bits = GetInt("BitsPerComponent", 8);
        long width = (long)columns * colors;
        if (columns < 1 || colors < 1 || bits != 8 || width > MaxDecodedStream)
            throw PdfSyntax.Invalid();
        int stride = (int)width;

        if (predictor == 2)
        {
            if (bytes.Length % stride != 0)
                throw PdfSyntax.Invalid();
            for (int row = 0; row < bytes.Length; row += stride)
                for (int col = colors; col < stride; col++)
                    bytes[row + col] = unchecked((byte)(bytes[row + col] + bytes[row + col - colors]));
            return bytes;
        }
        if (predictor < 10 || predictor > 15 || bytes.Length % (stride + 1) != 0)
            throw PdfSyntax.Invalid();
        var decoded = new byte[bytes.Length / (stride + 1) * stride];
        for (int row = 0, raw = 0; raw < bytes.Length; row += stride)
        {
            int filter = bytes[raw++];
            for (int col = 0; col < stride; col++)
            {
                int left = col >= colors ? decoded[row + col - colors] : 0;
                int up = row != 0 ? decoded[row + col - stride] : 0;
                int upperLeft = row != 0 && col >= colors ? decoded[row + col - colors - stride] : 0;
                int prediction = filter switch
                {
                    0 => 0, 1 => left, 2 => up, 3 => (left + up) / 2, 4 => Paeth(left, up, upperLeft),
                    _ => throw PdfSyntax.Invalid(),
                };
                decoded[row + col] = unchecked((byte)(bytes[raw++] + prediction));
            }
        }
        return decoded;
    }

    private static int Paeth(int left, int up, int upperLeft)
    {
        int estimate = left + up - upperLeft;
        int a = Math.Abs(estimate - left), b = Math.Abs(estimate - up), c = Math.Abs(estimate - upperLeft);
        return a <= b && a <= c ? left : b <= c ? up : upperLeft;
    }
}
