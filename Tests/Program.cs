using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using DocxProperties;

const string Cp = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties";
const string Dc = "http://purl.org/dc/elements/1.1/";
const string DcTerms = "http://purl.org/dc/terms/";
const string W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const string W15 = "http://schemas.microsoft.com/office/word/2012/wordml";
const string Ext = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties";
const string Custom = "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties";
const string Vt = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes";
const string Rel = "http://schemas.openxmlformats.org/package/2006/relationships";
const string Ct = "http://schemas.openxmlformats.org/package/2006/content-types";
const string MainXml = $"""
    <?xml version="1.0" encoding="utf-8"?>
    <w:document xmlns:w="{W}"><w:body><w:p><w:r><w:t>原正文 Original &amp; exact</w:t></w:r></w:p></w:body></w:document>
    """;
const string OfficeDocumentRelationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

var testRoot = Path.Combine(Path.GetTempPath(), "docx-properties-test-" + Guid.NewGuid().ToString("N"));
Directory.CreateDirectory(testRoot);
try
{
    RunTest("Keeps configured DOCX attributes and removes other metadata without changing ordinary content", () =>
    {
        string file = CreatePackage("原稿.docx", true);
        byte[] original = File.ReadAllBytes(file);
        var fixedTimes = new FileTimes(
            new(2025, 10, 1, 0, 30, 0, TimeSpan.FromHours(8)),
            new(2026, 2, 12, 13, 42, 10, TimeSpan.FromHours(8)),
            new(2026, 6, 30, 23, 59, 59, TimeSpan.FromHours(8)));
        var service = new DocxProcessor(() => fixedTimes);
        ProcessedDocument result = service.Process(file, testRoot);
        Check(result.Path != file, "Must create a new copy");
        AssertTimes(result.Path, fixedTimes);
        using (var output = ZipFile.OpenRead(result.Path))
        {
            Check(Read(output, "word/document.xml") == MainXml, "Ordinary Word XML bytes changed");
            var metadata = XDocument.Parse(Read(output, "props/core.xml")).Root!;
            var preservedCore = new HashSet<XName>
            {
                XName.Get("creator", Dc), XName.Get("lastModifiedBy", Cp), XName.Get("contributor", Dc),
                XName.Get("created", DcTerms), XName.Get("modified", DcTerms),
            };
            Check(preservedCore.SetEquals(metadata.Elements().Select(e => e.Name)), "only designated core properties may remain");
            Check(metadata.Element(XName.Get("creator", Dc))!.Value == "admin", "creator");
            Check(metadata.Element(XName.Get("lastModifiedBy", Cp))!.Value == "admin", "last modified by");
            Check(DateTimeOffset.Parse(metadata.Element(XName.Get("created", DcTerms))!.Value) == fixedTimes.Created, "embedded creation");
            Check(DateTimeOffset.Parse(metadata.Element(XName.Get("modified", DcTerms))!.Value) == fixedTimes.Modified, "embedded modification");
            Check(Read(output, "props/extended.xml").Contains("<Manager>admin</Manager>"), "manager");
            var extended = XDocument.Parse(Read(output, "props/extended.xml")).Root!;
            var preservedExtended = new HashSet<XName> { XName.Get("Manager", Ext), XName.Get("TotalTime", Ext) };
            Check(preservedExtended.SetEquals(extended.Elements().Select(e => e.Name)), "only manager and edit duration may remain");
            int minutes = ReadEditMinutes(output, "props/extended.xml");
            Check(minutes == result.EditMinutes && minutes >= 60 && minutes <= 600, "existing TotalTime must be replaced with 60–600 minutes");
            var comments = XDocument.Parse(Read(output, "word/comments.xml"));
            Check(comments.Descendants(XName.Get("comment", W)).Single().Attribute(XName.Get("author", W))!.Value == "admin", "comment author");
            Check(comments.Descendants(XName.Get("comment", W)).Single().Attribute(XName.Get("initials", W))!.Value == "admin", "comment initials");
            var persons = XDocument.Parse(Read(output, "word/people.xml"));
            Check(persons.Descendants(XName.Get("person", W15)).Count() == 1, "one normalized person entry");
            Check(!persons.ToString().Contains("@example"), "old attribution identifier");
            var custom = XDocument.Parse(Read(output, "props/custom.xml"));
            Check(custom.Root!.Elements().First().Value == "admin", "custom author");
            Check(custom.Root!.Elements().All(e => (string?)e.Attribute("name") is
                "Editor" or "Author Name" or "最后保存者" or "审核人" or "Comment Author"), "other custom properties removed");
        }
        Check(original.SequenceEqual(File.ReadAllBytes(file)), "source must remain byte-for-byte unchanged");
        var second = service.Process(file, testRoot);
        Check(result.Path != second.Path, "repeat must not overwrite output");
    });

    RunTest("Writes each configured personnel role including literal symbols and blank values", () =>
    {
        var personnel = new PersonnelSettings("作者 & <团队>", "『最后保存者』", "", "修订作者", "其他人员");
        string input = CreatePackage("individual-personnel.docx", true);
        var result = new DocxProcessor().Process(input, testRoot, personnel);
        AssertTimes(result.Path, result.Times);
        using var output = ZipFile.OpenRead(result.Path);
        var core = XDocument.Parse(Read(output, "props/core.xml")).Root!;
        var extended = XDocument.Parse(Read(output, "props/extended.xml")).Root!;
        var custom = XDocument.Parse(Read(output, "props/custom.xml")).Root!;
        var comments = XDocument.Parse(Read(output, "word/comments.xml"));
        var people = XDocument.Parse(Read(output, "word/people.xml"));
        var revisions = XDocument.Parse(Read(output, "word/header1.xml"));
        string CustomValue(string name) => custom.Elements().Single(e => (string?)e.Attribute("name") == name).Value;

        Check(core.Element(XName.Get("creator", Dc))!.Value == personnel.Author, "configured author is exact");
        Check(core.Element(XName.Get("lastModifiedBy", Cp))!.Value == personnel.LastSavedBy, "configured last saved by");
        Check(core.Element(XName.Get("contributor", Dc))!.Value == personnel.Other, "configured contributor");
        Check(extended.Element(XName.Get("Manager", Ext))!.Value == "", "blank manager clears the existing value");
        Check(CustomValue("Author Name") == personnel.Author, "configured custom author");
        Check(CustomValue("最后保存者") == personnel.LastSavedBy, "localized last saved by");
        Check(CustomValue("审核人") == personnel.Other, "configured custom reviewer");
        Check(CustomValue("Comment Author") == personnel.RevisionAuthor, "configured custom comment author");
        Check(CustomValue("Editor") == personnel.Other, "other personnel retained");
        Check(!custom.Elements().Any(e => (string?)e.Attribute("name") == "Project"), "non-personnel custom property removed");
        Check(comments.Descendants(XName.Get("comment", W)).Single().Attribute(XName.Get("author", W))!.Value == personnel.RevisionAuthor, "configured commenter");
        Check(revisions.Descendants(XName.Get("ins", W)).Single().Attribute(XName.Get("author", W))!.Value == personnel.RevisionAuthor, "configured revision author");
        Check(people.Descendants(XName.Get("person", W15)).Single().Attribute(XName.Get("author", W15))!.Value == personnel.RevisionAuthor, "configured modern comment attribution");
        Check(ReadEditMinutes(output, "props/extended.xml") == result.EditMinutes, "editing duration remains in use");
        Check(Read(output, "word/document.xml") == MainXml, "ordinary document XML remains exact");
    });

    RunTest("Adds standards-compliant core properties when missing", () =>
    {
        string file = CreatePackage("no-core.docx", false);
        var result = new DocxProcessor().Process(file, testRoot);
        AssertTimes(result.Path, result.Times);
        using var output = ZipFile.OpenRead(result.Path);
        Check(Read(output, "docProps/core.xml").Contains("admin"), "new core metadata");
        Check(Read(output, "_rels/.rels").Contains("docProps/core.xml"), "new core relationship");
        Check(Read(output, "[Content_Types].xml").Contains("/docProps/core.xml"), "new core content type");
        Check(Read(output, "_rels/.rels").Contains("docProps/app.xml"), "new extended relationship");
        Check(Read(output, "[Content_Types].xml").Contains("application/vnd.openxmlformats-officedocument.extended-properties+xml"), "new extended content type");
        int minutes = ReadEditMinutes(output, "docProps/app.xml");
        Check(minutes == result.EditMinutes && minutes >= 60 && minutes <= 600, "TotalTime for DOCX without extended metadata");
    });

    RunTest("Randomizes strictly ordered seconds inside the Beijing calendar range", () =>
    {
        var start = new DateTimeOffset(2025, 10, 1, 0, 0, 0, TimeSpan.FromHours(8));
        var end = new DateTimeOffset(2026, 7, 1, 0, 0, 0, TimeSpan.FromHours(8));
        var observed = new HashSet<FileTimes>();
        for (var i = 0; i < 500; i++)
        {
            var t = FileTimes.Random();
            Check(start <= t.Created && t.Created < t.Modified && t.Modified < t.Accessed && t.Accessed < end, "date range/order");
            Check(t.Created.Millisecond == 0 && t.Modified.Millisecond == 0 && t.Accessed.Millisecond == 0, "second-granularity result");
            observed.Add(t);
        }
        Check(observed.Count > 490, "random results should vary");
    });

    RunTest("Saves specified dates and seconds exactly, including dates outside the default range", () =>
    {
        string source = CreatePackage("specified.docx", true);
        var selected = new FileTimes(
            new(2023, 7, 8, 1, 2, 3, FileTimes.Beijing),
            new(2024, 1, 2, 12, 13, 14, FileTimes.Beijing),
            new(2026, 9, 20, 21, 22, 23, FileTimes.Beijing));
        var settings = TimeSettings.Default with { Randomize = false, Specified = selected };
        var result = new DocxProcessor().Process(source, testRoot, timeSettings: settings);
        Check(result.Times == selected, "exact dates and seconds returned");
        AssertTimes(result.Path, selected);
        using var output = ZipFile.OpenRead(result.Path);
        var core = XDocument.Parse(Read(output, "props/core.xml")).Root!;
        Check(DateTimeOffset.Parse(core.Element(XName.Get("created", DcTerms))!.Value) == selected.Created, "exact embedded creation");
        Check(DateTimeOffset.Parse(core.Element(XName.Get("modified", DcTerms))!.Value) == selected.Modified, "exact embedded modification");
    });

    RunTest("Samples the custom range inclusively and rejects ranges or times that cannot be ordered", () =>
    {
        var start = new DateTimeOffset(2024, 2, 29, 23, 59, 58, FileTimes.Beijing);
        var range = TimeSettings.Default with { RangeStart = start, RangeEnd = start.AddSeconds(2) };
        string source = CreatePackage("tight-random-range.docx", false);
        var result = new DocxProcessor().Process(source, testRoot, timeSettings: range);
        var smallest = new FileTimes(start, start.AddSeconds(1), start.AddSeconds(2));
        Check(result.Times == smallest, "all three seconds in the inclusive range must be used");
        AssertTimes(result.Path, smallest);

        var wide = range with { RangeStart = start.AddYears(-110), RangeEnd = start.AddYears(5) };
        var seen = new HashSet<FileTimes>();
        for (int i = 0; i < 100; i++)
        {
            FileTimes sample = wide.Generate();
            Check(wide.RangeStart <= sample.Created && sample.Created < sample.Modified
                && sample.Modified < sample.Accessed && sample.Accessed <= wide.RangeEnd, "wide random range and strict order");
            Check(sample.Created.Millisecond == 0 && sample.Modified.Millisecond == 0 && sample.Accessed.Millisecond == 0, "whole seconds");
            seen.Add(sample);
        }
        Check(seen.Count > 95, "random results vary in the custom range");

        var invalidRanges = new[]
        {
            range with { RangeEnd = start.AddSeconds(1) },
            range with { RangeEnd = start.AddSeconds(-1) },
            range with { Randomize = false, Specified = new FileTimes(start, start, start.AddSeconds(2)) },
        };
        int before = Directory.GetFiles(testRoot, "*_已处理*.docx").Length;
        foreach (TimeSettings invalid in invalidRanges)
        {
            try
            {
                new DocxProcessor().Process(source, testRoot, timeSettings: invalid);
                throw new Exception("Expected invalid time settings to fail.");
            }
            catch (ArgumentException) { }
        }
        Check(Directory.GetFiles(testRoot, "*_已处理*.docx").Length == before, "invalid time settings publish no new files");
    });

    RunTest("Removes PDF document properties and superseded revisions, while preserving page content", () =>
    {
        string input = Path.Combine(testRoot, "原稿.pdf");
        WriteTestPdf(input, incremental: true);
        byte[] before = File.ReadAllBytes(input);
        var service = new PdfMetadataCleaner();
        string output = service.Process(input, testRoot);
        string rewritten = Encoding.ASCII.GetString(File.ReadAllBytes(output));
        Check(!rewritten.Contains("/Info") && !rewritten.Contains("/Type /Metadata")
            && !rewritten.Contains("/PieceInfo") && !rewritten.Contains("/LastModified")
            && !rewritten.Contains("/ID ["), "removed property dictionaries, dates, and ID");
        Check(!rewritten.Contains("Historic secret") && !rewritten.Contains("Latest secret")
            && !rewritten.Contains("Private XMP") && !rewritten.Contains("Private app details"), "old property values must not survive");
        Check(rewritten.Contains("BT /F1 12 Tf 10 80 Td (Keep page text) Tj ET"),
            "page content stream is preserved");
        Check(rewritten.Contains("/MediaBox [0 0 120 120]") && rewritten.Contains("Keep attachment text")
            && rewritten.Contains("Keep comment author"), "page dimensions, attachment, and annotation remain");
        Check(before.SequenceEqual(File.ReadAllBytes(input)), "original PDF remains byte-for-byte unchanged");
        Check(service.Process(input, testRoot) != output, "PDF output must not overwrite an existing copy");
    });

    RunTest("Cleans compressed PDF objects and a predictor-encoded cross-reference stream", () =>
    {
        string input = Path.Combine(testRoot, "compressed.pdf");
        WriteCompressedPdf(input);
        string output = new PdfMetadataCleaner().Process(input, testRoot);
        string rewritten = Encoding.ASCII.GetString(File.ReadAllBytes(output));
        Check(!rewritten.Contains("Compressed secret") && !rewritten.Contains("/Info")
            && !rewritten.Contains("/ObjStm"), "compressed metadata and old containers removed");
        Check(rewritten.Contains("/Type /Page") && rewritten.Contains("Keep compressed page"), "compressed page retained");
    });

    RunTest("Rejects signed, encrypted, and invalid PDFs without producing a copy", () =>
    {
        var service = new PdfMetadataCleaner();
        foreach (string mode in new[] { "signed", "encrypted", "broken" })
        {
            string input = Path.Combine(testRoot, mode + ".pdf");
            if (mode == "broken") File.WriteAllText(input, "%PDF-1.7 incomplete");
            else WriteTestPdf(input, signed: mode == "signed", encrypted: mode == "encrypted");
            try
            {
                service.Process(input, testRoot);
                throw new Exception("Expected the unsupported PDF to be rejected: " + mode);
            }
            catch (InvalidDataException) { }
            Check(!Directory.GetFiles(testRoot, mode + "_*.pdf").Any(), "rejected PDF created output");
        }
    });
    RunTest("Rejects an invalid package and publishes no partial result", () =>
    {
        string file = Path.Combine(testRoot, "broken.docx");
        File.WriteAllText(file, "not a DOCX");
        try
        {
            new DocxProcessor().Process(file, testRoot);
            throw new Exception("expected a package error");
        }
        catch (InvalidDataException) { }
        Check(!Directory.GetFiles(testRoot, "broken_*").Any(), "invalid input produced a result");
        Check(!Directory.GetFiles(testRoot, "*.tmp").Any(), "staging file remained");
    });

    RunTest("Rejects a digitally signed DOCX without touching the source", () =>
    {
        string file = CreatePackage("signed.docx", false);
        using (var zip = ZipFile.Open(file, ZipArchiveMode.Update))
        using (var writer = new StreamWriter(zip.CreateEntry("_xmlsignatures/sig1.xml").Open()))
            writer.Write("<signature />");
        try
        {
            new DocxProcessor().Process(file, testRoot);
            throw new Exception("expected a signature error");
        }
        catch (InvalidDataException ex)
        {
            Check(ex.Message.Contains("数字签名"), "signature rejection reason");
        }
    });
}
finally
{
    foreach (string file in Directory.EnumerateFiles(testRoot))
        File.Delete(file);
    Directory.Delete(testRoot);
}

string CreatePackage(string name, bool metadata)
{
    string path = Path.Combine(testRoot, name);
    using var zip = ZipFile.Open(path, ZipArchiveMode.Create);
    Write(zip, "[Content_Types].xml", $"""
        <Types xmlns="{Ct}">
         <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
         <Default Extension="xml" ContentType="application/xml"/>
         <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
         {(metadata ? """<Override PartName="/props/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>""" : "")}
        </Types>
        """);
    Write(zip, "_rels/.rels", $"""
        <Relationships xmlns="{Rel}">
         <Relationship Id="rId1" Type="{OfficeDocumentRelationships}/officeDocument" Target="word/document.xml"/>
         {(metadata ? $"""
          <Relationship Id="rId2" Type="{Rel}/metadata/core-properties" Target="/props/core.xml"/>
          <Relationship Id="rId3" Type="{OfficeDocumentRelationships}/extended-properties" Target="props/extended.xml"/>
          <Relationship Id="rId4" Type="{OfficeDocumentRelationships}/custom-properties" Target="props/custom.xml"/>
          """ : "")}
        </Relationships>
        """);
    Write(zip, "word/document.xml", MainXml);
    if (metadata)
    {
        Write(zip, "props/core.xml", $"""<cp:coreProperties xmlns:cp="{Cp}" xmlns:dc="{Dc}"><dc:creator>Old</dc:creator><cp:lastModifiedBy>Previous</cp:lastModifiedBy><dc:contributor>Old contributor</dc:contributor><dc:title>Private title</dc:title><dc:subject>Private subject</dc:subject><dc:description>Private comments</dc:description><cp:keywords>Private list</cp:keywords><cp:category>Private category</cp:category><cp:revision>42</cp:revision><cp:contentStatus>Private status</cp:contentStatus><cp:lastPrinted>2024-03-01T12:00:00Z</cp:lastPrinted></cp:coreProperties>""");
        Write(zip, "props/extended.xml", $"""<Properties xmlns="{Ext}"><Manager>旧负责人</Manager><Company>原公司</Company><Template>Private template</Template><Pages>8</Pages><Application>Private Writer</Application><TotalTime>999</TotalTime></Properties>""");
        Write(zip, "props/custom.xml", $"""
            <Properties xmlns="{Custom}" xmlns:vt="{Vt}">
              <property pid="2" name="Editor"><vt:lpwstr>Old person</vt:lpwstr></property>
              <property pid="4" name="Author Name"><vt:lpwstr>Old Author</vt:lpwstr></property>
              <property pid="5" name="最后保存者"><vt:lpwstr>Old Saver</vt:lpwstr></property>
              <property pid="6" name="审核人"><vt:lpwstr>Old Reviewer</vt:lpwstr></property>
              <property pid="7" name="Comment Author"><vt:lpwstr>Old Editor</vt:lpwstr></property>
              <property pid="3" name="Project"><vt:lpwstr>内容文本</vt:lpwstr></property>
            </Properties>
            """);
        Write(zip, "word/comments.xml", $"""<w:comments xmlns:w="{W}"><w:comment w:author="Old" w:initials="O" w:id="0"><w:p/></w:comment></w:comments>""");
        Write(zip, "word/header1.xml", $"""<w:hdr xmlns:w="{W}"><w:p><w:ins w:author="Old" w:id="1"><w:r><w:t>tracked</w:t></w:r></w:ins></w:p></w:hdr>""");
        Write(zip, "word/people.xml", $"""
            <w15:people xmlns:w15="{W15}">
              <w15:person w15:author="Old"><w15:presenceInfo w15:userId="old@example.test" w15:providerId="AD"/></w15:person>
              <w15:person w15:author="Previous"/>
            </w15:people>
            """);
    }
    return path;
}

static void Write(ZipArchive archive, string path, string content)
{
    using var writer = new StreamWriter(archive.CreateEntry(path).Open());
    writer.Write(content);
}

static string Read(ZipArchive archive, string path)
{
    using var reader = new StreamReader(archive.GetEntry(path)!.Open());
    return reader.ReadToEnd();
}

static void WriteTestPdf(string path, bool incremental = false, bool signed = false, bool encrypted = false)
{
    using var buffer = new MemoryStream();
    void WriteAscii(string text)
    {
        byte[] bytes = Encoding.ASCII.GetBytes(text);
        buffer.Write(bytes, 0, bytes.Length);
    }
    var offsets = new List<long> { 0 };
    void Object(string text)
    {
        int id = offsets.Count;
        offsets.Add(buffer.Position);
        WriteAscii($"{id} 0 obj\n{text}\nendobj\n");
    }
    string StreamObject(string content, string fields = "") =>
        $"<< /Length {Encoding.ASCII.GetByteCount(content)} {fields} >>\nstream\n{content}\nendstream";

    WriteAscii("%PDF-1.7\n");
    string perm = signed ? " /Perms << /DocMDP 12 0 R >>" : "";
    Object("<< /Type /Catalog /Pages 2 0 R /Metadata 7 0 R /PieceInfo << /Source 8 0 R >> /LastModified (D:20241104101010)"
        + " /Names << /EmbeddedFiles << /Names [(keep.txt) 10 0 R] >> >>" + perm + " >>");
    Object("<< /Type /Pages /Kids [3 0 R] /Count 1 >>");
    Object("<< /Type /Page /Parent 2 0 R /MediaBox [0 0 120 120] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> /Annots [9 0 R] >>");
    Object(StreamObject("BT /F1 12 Tf 10 80 Td (Keep page text) Tj ET"));
    Object("<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>");
    Object("<< /Author (Historic secret) /CustomProperty (Private data) /EditDate (Historic edit) >>");
    Object(StreamObject("<xmp>Private XMP</xmp>", "/Type /Metadata /Subtype /XML"));
    Object("<< /Private (Private app details) >>");
    Object("<< /Type /Annot /Subtype /Text /Rect [1 1 2 2] /T (Keep comment author) /Contents (Keep comment) >>");
    Object("<< /Type /Filespec /F (keep.txt) /EF << /F 11 0 R >> >>");
    Object(StreamObject("Keep attachment text", "/Type /EmbeddedFile"));
    Object(signed ? "<< /Type /Sig /ByteRange [0 1 2 3] /Contents <abcd> >>" : "<< >>");
    Object("<< /Filter /Standard >>");
    long previous = buffer.Position;
    WriteAscii($"xref\n0 {offsets.Count}\n0000000000 65535 f \n");
    foreach (long offset in offsets.Skip(1))
        WriteAscii($"{offset:0000000000} 00000 n \n");
    string encryption = encrypted ? " /Encrypt 13 0 R" : "";
    WriteAscii($"trailer\n<< /Size {offsets.Count} /Root 1 0 R /Info 6 0 R /ID [<aabb><ccdd>]{encryption} >>\nstartxref\n{previous}\n%%EOF\n");
    if (incremental)
    {
        long infoOffset = buffer.Position;
        WriteAscii("6 0 obj\n<< /Author (Latest secret) /LastSavedBy (Latest editor) >>\nendobj\n");
        long newest = buffer.Position;
        WriteAscii($"xref\n6 1\n{infoOffset:0000000000} 00000 n \ntrailer\n"
            + $"<< /Size {offsets.Count} /Root 1 0 R /Info 6 0 R /Prev {previous} >>\nstartxref\n{newest}\n%%EOF\n");
    }
    File.WriteAllBytes(path, buffer.ToArray());
}

static void WriteCompressedPdf(string path)
{
    using var buffer = new MemoryStream();
    void WriteAscii(string text)
    {
        byte[] bytes = Encoding.ASCII.GetBytes(text);
        buffer.Write(bytes, 0, bytes.Length);
    }
    void WriteStream(int id, string dictionary, byte[] bytes)
    {
        WriteAscii($"{id} 0 obj\n<< /Length {bytes.Length} {dictionary} >>\nstream\n");
        buffer.Write(bytes, 0, bytes.Length);
        WriteAscii("\nendstream\nendobj\n");
    }
    byte[] Flate(byte[] bytes)
    {
        using var encoded = new MemoryStream();
        encoded.WriteByte(0x78);
        encoded.WriteByte(0x9c);
        using (var deflate = new DeflateStream(encoded, CompressionLevel.Optimal, true))
            deflate.Write(bytes, 0, bytes.Length);
        uint a = 1, b = 0;
        foreach (byte value in bytes)
        {
            a = (a + value) % 65521;
            b = (b + a) % 65521;
        }
        uint checksum = b << 16 | a;
        for (int shift = 24; shift >= 0; shift -= 8)
            encoded.WriteByte((byte)(checksum >> shift));
        return encoded.ToArray();
    }
    WriteAscii("%PDF-1.7\n");
    long body = buffer.Position;
    WriteStream(4, "", Encoding.ASCII.GetBytes("BT (Keep compressed page) Tj ET"));
    var objects = new[]
    {
        "<< /Type /Catalog /Pages 2 0 R >>", "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
        "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 100 100] /Contents 4 0 R >>",
        "<< /Author (Compressed secret) /CreationDate (D:20241103101010) >>",
    };
    int[] ids = { 1, 2, 3, 5 };
    string header = "";
    string payload = "";
    for (int i = 0; i < ids.Length; i++)
    {
        header += $"{ids[i]} {payload.Length} ";
        payload += objects[i] + " ";
    }
    long compressed = buffer.Position;
    WriteStream(6, $"/Type /ObjStm /N 4 /First {header.Length} /Filter /FlateDecode", Flate(Encoding.ASCII.GetBytes(header + payload)));
    long crossRef = buffer.Position;
    var rows = new[] { (0, 0L, 65535), (2, 6L, 0), (2, 6L, 1), (2, 6L, 2),
        (1, body, 0), (2, 6L, 3), (1, compressed, 0), (1, crossRef, 0) };
    var bytes = new List<byte>();
    var previous = new byte[7];
    foreach (var (type, second, third) in rows)
    {
        byte[] current = { (byte)type, (byte)(second >> 24), (byte)(second >> 16), (byte)(second >> 8), (byte)second,
            (byte)(third >> 8), (byte)third };
        bytes.Add(2);
        for (int i = 0; i < current.Length; i++) bytes.Add(unchecked((byte)(current[i] - previous[i])));
        previous = current;
    }
    WriteStream(7, "/Type /XRef /Size 8 /Root 1 0 R /Info 5 0 R /W [1 4 2] /Filter /FlateDecode "
        + "/DecodeParms << /Predictor 12 /Columns 7 >>", Flate(bytes.ToArray()));
    WriteAscii($"startxref\n{crossRef}\n%%EOF\n");
    File.WriteAllBytes(path, buffer.ToArray());
}
static int ReadEditMinutes(ZipArchive archive, string path)
{
    XElement root = XDocument.Parse(Read(archive, path)).Root!;
    return (int)root.Elements(XName.Get("TotalTime", Ext)).Single();
}

static void AssertTimes(string path, FileTimes expected)
{
    Check(File.GetCreationTimeUtc(path) == expected.Created.UtcDateTime, "Windows creation time");
    Check(File.GetLastWriteTimeUtc(path) == expected.Modified.UtcDateTime, "Windows modification time");
    Check(File.GetLastAccessTimeUtc(path) == expected.Accessed.UtcDateTime, "Windows access time");
}

static void Check(bool condition, string failure)
{
    if (!condition) throw new Exception(failure);
}

static void RunTest(string name, Action test)
{
    test();
    Console.WriteLine($"PASS {name}");
}
