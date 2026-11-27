using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;

namespace DocxProperties;

/// <summary>Removes document properties from a PDF and writes a fresh copy without old revisions.</summary>
public sealed class PdfMetadataCleaner
{
    private const int MaxInputSize = 256 * 1024 * 1024;

    /// <summary>Cleans one unencrypted, unsigned PDF. The original is kept and the new path is returned.</summary>
    public string Process(string source, string outputDirectory)
    {
        if (!string.Equals(Path.GetExtension(source), ".pdf", StringComparison.OrdinalIgnoreCase))
            throw new InvalidDataException("请选择 .pdf 文件。");
        byte[] bytes;
        using (var input = new FileStream(source, FileMode.Open, FileAccess.Read, FileShare.Read))
        {
            if (input.Length > MaxInputSize)
                throw new InvalidDataException("PDF 超过 256 MB。");
            bytes = new byte[(int)input.Length];
            for (int position = 0; position < bytes.Length;)
            {
                int read = input.Read(bytes, position, bytes.Length - position);
                if (read == 0)
                    throw PdfSyntax.Invalid();
                position += read;
            }
        }

        var document = new PdfStructure(bytes);
        var rewrite = new PdfRewrite(document);
        Directory.CreateDirectory(outputDirectory);
        string stage = Path.Combine(outputDirectory, ".pdf-" + Guid.NewGuid().ToString("N") + ".tmp");
        bool owned = false;
        try
        {
            using (var output = new FileStream(stage, FileMode.CreateNew, FileAccess.Write, FileShare.None, 65536))
            {
                owned = true;
                rewrite.Write(output);
                output.Flush(true);
            }
            return LocalOutput.PublishUnique(stage, outputDirectory, Path.GetFileNameWithoutExtension(source), "_已清除属性", ".pdf");
        }
        finally
        {
            if (owned)
                LocalOutput.RemoveCreatedFile(stage);
        }
    }
}

/// <summary>Copies only the live object graph. Unreferenced data and superseded revisions never enter the output.</summary>
internal sealed class PdfRewrite
{
    private static readonly PdfAtom Null = new("null");
    private readonly PdfStructure document;
    private readonly SortedDictionary<int, (PdfReference Reference, PdfValue Value)> reachable = new();
    private readonly HashSet<PdfReference> visited = new();
    private readonly Queue<(PdfReference Reference, PdfValue Value)> pending = new();

    internal PdfRewrite(PdfStructure document)
    {
        this.document = document;
        if (document.Resolve(document.Root) is not PdfDictionary root || !root.IsName("Type", "Catalog")
            || root.Get("Pages") is not PdfReference pages || document.Resolve(pages) is not PdfDictionary)
            throw PdfSyntax.Invalid();
        Include(document.Root, root);
        while (pending.Count > 0)
        {
            var item = pending.Dequeue();
            reachable.Add(item.Reference.Number, (item.Reference, Clean(item.Value)));
        }
    }

    private void Include(PdfReference reference, PdfValue value)
    {
        if (visited.Add(reference))
            pending.Enqueue((reference, value));
    }

    /// <summary>Copies reachable values and strips property streams without editing page or attachment data.</summary>
    private PdfValue Clean(PdfValue value)
    {
        switch (value)
        {
            case PdfReference reference:
                var target = document.Resolve(reference);
                if (target is null || IsMetadataStream(target))
                    return Null;
                Include(reference, target);
                return reference;
            case PdfArray array:
                return new PdfArray(array.Values.Select(Clean).ToList());
            case PdfStream stream:
                return new PdfStream(CleanDictionary(stream.Properties, stream.Bytes.Count), stream.Bytes);
            case PdfDictionary dict:
                return CleanDictionary(dict, null);
            default:
                return value;
        }
    }

    private PdfDictionary CleanDictionary(PdfDictionary dict, int? length)
    {
        if (dict.IsName("Type", "Sig") || dict.IsName("Type", "DocTimeStamp")
            || (dict.Get("ByteRange") is PdfArray && dict.Get("Contents") is PdfValue))
            throw new InvalidDataException("PDF 包含数字签名，清除属性会使签名失效。");

        bool metadataHost = dict.IsName("Type", "Catalog") || dict.IsName("Type", "Page") || dict.IsName("Subtype", "Form");
        var fields = new List<PdfField>(dict.Fields.Count);
        foreach (PdfField field in dict.Fields)
        {
            string? name = field.Key.Name;
            if (metadataHost && (name == "Metadata" || name == "PieceInfo" || name == "LastModified"))
                continue;
            if (name == "Metadata" && IsMetadataStream(field.Value is PdfReference reference
                    ? document.Resolve(reference) : field.Value))
                continue;
            if (length.HasValue && name == "Length")
                continue;
            fields.Add(new PdfField(field.Key, Clean(field.Value)));
        }
        if (length.HasValue)
            fields.Add(new PdfField(new PdfAtom("/Length", "Length"),
                new PdfAtom(length.Value.ToString(CultureInfo.InvariantCulture))));
        return new PdfDictionary(fields);
    }

    private static bool IsMetadataStream(PdfValue? value) =>
        value is PdfStream stream && stream.Properties.IsName("Type", "Metadata");

    /// <summary>Serializes the filtered graph with one new cross-reference table and trailer.</summary>
    internal void Write(Stream output)
    {
        Text(output, document.Header + "\n%\u00e2\u00e3\u00cf\u00d3\n");
        var positions = new Dictionary<int, long>();
        foreach (var item in reachable.Values)
        {
            positions.Add(item.Reference.Number, output.Position);
            Text(output, FormattableString.Invariant($"{item.Reference.Number} {item.Reference.Generation} obj\n"));
            Value(output, item.Value);
            Text(output, "\nendobj\n");
        }

        long xref = output.Position;
        int largest = reachable.Keys.Last();
        int NextFree(int number)
        {
            while (number <= largest && positions.ContainsKey(number))
                number++;
            return number <= largest ? number : 0;
        }
        Text(output, FormattableString.Invariant($"xref\n0 {largest + 1}\n{NextFree(1):0000000000} 65535 f \n"));
        for (int i = 1; i <= largest; i++)
        {
            if (positions.TryGetValue(i, out long position))
                Text(output, FormattableString.Invariant($"{position:0000000000} {reachable[i].Reference.Generation:00000} n \n"));
            else
                Text(output, FormattableString.Invariant($"{NextFree(i + 1):0000000000} 00000 f \n"));
        }
        var root = document.Root;
        Text(output, FormattableString.Invariant(
            $"trailer\n<< /Size {largest + 1} /Root {root.Number} {root.Generation} R >>\nstartxref\n{xref}\n%%EOF\n"));
    }

    private static void Value(Stream output, PdfValue value)
    {
        switch (value)
        {
            case PdfAtom atom:
                Text(output, atom.Raw);
                return;
            case PdfReference reference:
                Text(output, FormattableString.Invariant($"{reference.Number} {reference.Generation} R"));
                return;
            case PdfArray array:
                Text(output, "[");
                for (int i = 0; i < array.Values.Count; i++)
                {
                    if (i != 0)
                        Text(output, " ");
                    Value(output, array.Values[i]);
                }
                Text(output, "]");
                return;
            case PdfStream stream:
                Value(output, stream.Properties);
                Text(output, "\nstream\n");
                output.Write(stream.Bytes.Array!, stream.Bytes.Offset, stream.Bytes.Count);
                Text(output, "\nendstream");
                return;
            case PdfDictionary dict:
                Text(output, "<<");
                foreach (PdfField field in dict.Fields)
                {
                    Text(output, " " + field.Key.Raw + " ");
                    Value(output, field.Value);
                }
                Text(output, " >>");
                return;
            default:
                throw PdfSyntax.Invalid();
        }
    }

    private static void Text(Stream output, string value)
    {
        byte[] bytes = PdfSyntax.BytesEncoding.GetBytes(value);
        output.Write(bytes, 0, bytes.Length);
    }
}
