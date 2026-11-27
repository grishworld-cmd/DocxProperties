using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Xml;
using System.Xml.Linq;

namespace DocxProperties;

/// <summary>Identifies the new copy, its file times, and the edit duration written to Word metadata.</summary>
public sealed record ProcessedDocument(string Path, FileTimes Times, int EditMinutes);

/// <summary>Names for the editable Word attribution roles. An empty name clears the corresponding value.</summary>
public sealed record PersonnelSettings(string Author, string LastSavedBy, string Manager, string RevisionAuthor, string Other)
{
    private const string DefaultName = "admin";

    public static PersonnelSettings Default { get; } = new(DefaultName, DefaultName, DefaultName, DefaultName, DefaultName);

    /// <summary>Rejects names that cannot be represented in the underlying Word XML.</summary>
    internal void Validate()
    {
        foreach (string value in new[] { Author, LastSavedBy, Manager, RevisionAuthor, Other })
            XmlConvert.VerifyXmlChars(value);
    }
}

/// <summary>Updates Word attribution and writes Windows timestamps without changing the original file.</summary>
public sealed class DocxProcessor
{

    private const long MaxArchiveBytes = 256L * 1024 * 1024;
    private const long MaxExpandedBytes = 768L * 1024 * 1024;
    private const long MaxXmlBytes = 64L * 1024 * 1024;
    private const int MaxEntries = 16000;
    private static readonly XNamespace Cp = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties";
    private static readonly XNamespace Dc = "http://purl.org/dc/elements/1.1/";
    private static readonly XNamespace Dcterms = "http://purl.org/dc/terms/";
    private static readonly XNamespace Xsi = "http://www.w3.org/2001/XMLSchema-instance";
    private static readonly XNamespace PkgRel = "http://schemas.openxmlformats.org/package/2006/relationships";
    private static readonly XNamespace Ct = "http://schemas.openxmlformats.org/package/2006/content-types";
    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static readonly XNamespace Ws = "http://purl.oclc.org/ooxml/wordprocessingml/main";
    private static readonly XNamespace W15 = "http://schemas.microsoft.com/office/word/2012/wordml";
    private const string RelBase = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
    private const string StrictRelBase = "http://purl.oclc.org/ooxml/officeDocument/relationships/";
    private const string CoreRel = "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties";
    private const string CoreType = "application/vnd.openxmlformats-package.core-properties+xml";
    private const string ExtendedRel = RelBase + "extended-properties";
    private const string StrictExtendedRel = StrictRelBase + "extendedProperties";
    private const string ExtendedType = "application/vnd.openxmlformats-officedocument.extended-properties+xml";
    private static readonly XNamespace Extended = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties";
    private static readonly XNamespace StrictExtended = "http://purl.oclc.org/ooxml/officeDocument/extendedProperties";
    private static readonly XNamespace Custom = "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties";
    private static readonly XNamespace StrictCustom = "http://purl.oclc.org/ooxml/officeDocument/customProperties";
    private static readonly XNamespace Variant = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes";
    private static readonly XNamespace StrictVariant = "http://purl.oclc.org/ooxml/officeDocument/docPropsVTypes";
    private const int MinEditMinutes = 60;
    private const int MaxEditMinutes = 600;
    private const string MainType = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml";
    private readonly Func<FileTimes> chooseTimes;

    /// <param name="chooseTimes">Optional clock generator, primarily for reproducible verification.</param>
    public DocxProcessor(Func<FileTimes>? chooseTimes = null) => this.chooseTimes = chooseTimes ?? FileTimes.Random;

    /// <summary>Creates a verified copy in the destination, using a suffix if its name is taken.</summary>
    /// <exception cref="InvalidDataException">Invalid, signed, oversized, or unsupported Word package.</exception>
    /// <exception cref="IOException">Input or output cannot be safely read, written, or timestamped.</exception>
    public ProcessedDocument Process(string source, string outputDirectory,
        PersonnelSettings? personnel = null, TimeSettings? timeSettings = null)
    {
        if (!string.Equals(Path.GetExtension(source), ".docx", StringComparison.OrdinalIgnoreCase))
            throw new InvalidDataException("请选择 .docx 文件。");

        personnel ??= PersonnelSettings.Default;
        personnel.Validate();

        FileTimes times = timeSettings?.Generate() ?? chooseTimes();
        if (!times.IsValid)
            throw new InvalidOperationException("生成的时间无效或顺序错误。");

        using var rng = RandomNumberGenerator.Create();
        int editMinutes = MinEditMinutes + (int)RandomValues.Below(rng, MaxEditMinutes - MinEditMinutes + 1);

        Directory.CreateDirectory(outputDirectory);
        string stage = Path.Combine(outputDirectory, ".docx-" + Guid.NewGuid().ToString("N") + ".tmp");
        bool ownsStage = false;
        try
        {
            using (var input = new FileStream(source, FileMode.Open, FileAccess.Read, FileShare.Read))
            {
                if (input.Length > MaxArchiveBytes)
                    throw new InvalidDataException("文件超过 256 MB。");
                using var original = new ZipArchive(input, ZipArchiveMode.Read);
                using var output = new FileStream(stage, FileMode.CreateNew, FileAccess.Write, FileShare.None);
                ownsStage = true;
                using (var result = new ZipArchive(output, ZipArchiveMode.Create, true))
                    RewritePackage(original, result, times, editMinutes, personnel);
                output.Flush(true);
            }

            ApplyAndVerifyTimes(stage, times);
            string finalPath = LocalOutput.PublishUnique(stage, outputDirectory, Path.GetFileNameWithoutExtension(source), "_已处理", ".docx");
            ownsStage = false;
            try
            {
                VerifyTimes(finalPath, times);
                return new ProcessedDocument(finalPath, times, editMinutes);
            }
            catch
            {
                LocalOutput.RemoveCreatedFile(finalPath);
                throw;
            }
        }
        finally
        {
            if (ownsStage) LocalOutput.RemoveCreatedFile(stage);
        }
    }

    /// <summary>Validates the OPC manifest and rewrites attribution while preserving unrelated part bytes.</summary>
    private static void RewritePackage(ZipArchive source, ZipArchive result, FileTimes times, int editMinutes, PersonnelSettings personnel)
    {
        if (source.Entries.Count > MaxEntries)
            throw new InvalidDataException("DOCX 内部项目数量超出限制。");
        var entries = new Dictionary<string, ZipArchiveEntry>(StringComparer.OrdinalIgnoreCase);
        long expandedBytes = 0;
        foreach (ZipArchiveEntry entry in source.Entries)
        {
            string name = entry.FullName;
            if (!IsPackagePath(name) || entries.ContainsKey(name))
                throw new InvalidDataException("DOCX 包含无效或重复的内部路径。");
            if (name.StartsWith("_xmlsignatures/", StringComparison.OrdinalIgnoreCase))
                throw new InvalidDataException("文件包含数字签名，修改会使签名失效。");
            if (entry.Length > MaxExpandedBytes - expandedBytes)
                throw new InvalidDataException("DOCX 解压后的体积超过限制。");
            expandedBytes += entry.Length;
            entries.Add(name, entry);
        }

        const string relPath = "_rels/.rels";
        const string typePath = "[Content_Types].xml";
        var relationships = LoadRequired(entries, relPath, PkgRel + "Relationships");
        var contentTypes = LoadRequired(entries, typePath, Ct + "Types");
        var relElements = relationships.Root!.Elements(PkgRel + "Relationship").ToList();
        if (relElements.Any(rel => ((string?)rel.Attribute("Type") ?? "").IndexOf("/digital-signature/", StringComparison.OrdinalIgnoreCase) >= 0))
            throw new InvalidDataException("文件包含数字签名，修改会使签名失效。");

        string mainPath = ResolveRelationship(relElements, entries, RelBase + "officeDocument", StrictRelBase + "officeDocument")
            ?? throw new InvalidDataException("找不到 Word 正文。");
        bool isDocx = contentTypes.Root!.Elements(Ct + "Override").Any(type =>
            string.Equals(NormalizeTarget((string?)type.Attribute("PartName")), mainPath, StringComparison.OrdinalIgnoreCase)
            && (string?)type.Attribute("ContentType") == MainType);
        if (!isDocx)
            throw new InvalidDataException("文件不是普通的 Word .docx 文档。");

        string? corePath = ResolveRelationship(relElements, entries, CoreRel);
        string? extendedPath = ResolveRelationship(relElements, entries, ExtendedRel, StrictExtendedRel, StrictRelBase + "extended-properties");
        string? customPath = ResolveRelationship(relElements, entries,
            RelBase + "custom-properties", StrictRelBase + "customProperties", StrictRelBase + "custom-properties");
        var updates = new Dictionary<string, XDocument>(StringComparer.OrdinalIgnoreCase);
        XDocument core;
        if (corePath is null)
        {
            corePath = RegisterPropertiesPart(entries, relationships, contentTypes, "core", CoreRel, CoreType);
            core = new XDocument(new XElement(Cp + "coreProperties",
                new XAttribute(XNamespace.Xmlns + "cp", Cp.NamespaceName),
                new XAttribute(XNamespace.Xmlns + "dc", Dc.NamespaceName)));
            updates[relPath] = relationships;
            updates[typePath] = contentTypes;
        }
        else
        {
            core = LoadRequired(entries, corePath, Cp + "coreProperties");
        }

        XElement properties = core.Root!;
        bool hasContributor = properties.Element(Dc + "contributor") is not null;
        // Rebuild from the configured values so optional fields and their old values are removed.
        properties.RemoveNodes();
        SetValue(properties, Dc + "creator", personnel.Author);
        SetValue(properties, Cp + "lastModifiedBy", personnel.LastSavedBy);
        if (hasContributor)
            SetValue(properties, Dc + "contributor", personnel.Other);
        properties.SetAttributeValue(XNamespace.Xmlns + "dcterms", Dcterms.NamespaceName);
        SetCoreTime(properties, "created", times.Created);
        SetCoreTime(properties, "modified", times.Modified);
        updates.Add(corePath, core);

        XDocument extended;
        if (extendedPath is null)
        {
            bool strict = relElements.Any(rel => (string?)rel.Attribute("Type") == StrictRelBase + "officeDocument");
            extendedPath = RegisterPropertiesPart(entries, relationships, contentTypes, "app",
                strict ? StrictExtendedRel : ExtendedRel, ExtendedType);
            extended = new XDocument(new XElement((strict ? StrictExtended : Extended) + "Properties"));
            updates[relPath] = relationships;
            updates[typePath] = contentTypes;
        }
        else
        {
            extended = LoadXml(entries[extendedPath]);
        }

        var extendedRoot = extended.Root!;
        if (extendedRoot.Name != Extended + "Properties" && extendedRoot.Name != StrictExtended + "Properties")
            throw new InvalidDataException("DOCX 扩展属性格式无效。");
        var extendedPersonnel = extendedRoot.Elements()
            .Select(property => (property.Name, Value: PersonValue(property.Name.LocalName, personnel)))
            .ToArray();
        extendedRoot.RemoveNodes();
        foreach (var property in extendedPersonnel)
            if (property.Value is not null)
                SetValue(extendedRoot, property.Name, property.Value);
        SetValue(extendedRoot, extendedRoot.Name.Namespace + "Manager", personnel.Manager);
        // Word stores total edit time in whole minutes in the extended properties part.
        SetValue(extendedRoot, extendedRoot.Name.Namespace + "TotalTime", editMinutes.ToString(CultureInfo.InvariantCulture));
        updates[extendedPath] = extended;
        if (customPath is not null)
        {
            XDocument custom = LoadXml(entries[customPath]);
            XElement root = custom.Root!;
            if (root.Name != Custom + "Properties" && root.Name != StrictCustom + "Properties")
                throw new InvalidDataException("DOCX 自定义属性格式无效。");
            var oldProperties = root.Elements(root.Name.Namespace + "property").ToArray();
            var variantNamespace = root.Name.Namespace == StrictCustom ? StrictVariant : Variant;
            root.RemoveNodes();
            foreach (XElement property in oldProperties)
            {
                string? value = PersonValue((string?)property.Attribute("name"), personnel);
                if (value is null)
                    continue;

                // A kept property must use the configured value instead of a link to its old source.
                property.Attribute("linkTarget")?.Remove();
                property.ReplaceNodes(new XElement(variantNamespace + "lpwstr", value));
                root.Add(property);
            }
            updates[customPath] = custom;
        }
        // Comments and tracked changes refer to the author by name. IDs and content remain intact.
        string wordFolder = mainPath.LastIndexOf('/') < 0 ? "" : mainPath.Substring(0, mainPath.LastIndexOf('/') + 1);
        var buffer = new byte[65536];
        foreach (ZipArchiveEntry entry in source.Entries)
        {
            string name = entry.FullName;
            if (updates.TryGetValue(name, out XDocument? changedPart))
            {
                SaveXml(result, name, changedPart, entry);
                continue;
            }

            bool isMain = string.Equals(name, mainPath, StringComparison.OrdinalIgnoreCase);
            if (isMain || (name.EndsWith(".xml", StringComparison.OrdinalIgnoreCase) &&
                (wordFolder.Length == 0 || name.StartsWith(wordFolder, StringComparison.OrdinalIgnoreCase))))
            {
                XDocument story = LoadXml(entry);
                if (isMain && story.Root?.Name != W + "document" && story.Root?.Name != Ws + "document")
                    throw new InvalidDataException("Word 正文格式无效。");
                if (RewriteWordAttribution(story, personnel.RevisionAuthor))
                {
                    SaveXml(result, name, story, entry);
                    continue;
                }
            }

            var copy = result.CreateEntry(name, CompressionLevel.Optimal);
            copy.LastWriteTime = entry.LastWriteTime;
            copy.ExternalAttributes = entry.ExternalAttributes;
            using var from = entry.Open();
            using var to = copy.Open();
            CopyExactly(from, to, entry.Length, buffer);
        }
        foreach (var updated in updates.Where(item => !entries.ContainsKey(item.Key)))
            SaveXml(result, updated.Key, updated.Value, null);
    }

    /// <summary>Registers a new metadata part at an unused path with its OPC relationship and content type.</summary>
    private static string RegisterPropertiesPart(Dictionary<string, ZipArchiveEntry> entries, XDocument relationships,
        XDocument contentTypes, string stem, string relationType, string contentType)
    {
        string path = $"docProps/{stem}.xml";
        int suffix = 2;
        while (entries.ContainsKey(path))
            path = $"docProps/{stem}-{suffix++}.xml";

        var links = relationships.Root!;
        string id = "rIdDocxProperties";
        int idSuffix = 2;
        while (links.Elements(PkgRel + "Relationship").Any(rel => (string?)rel.Attribute("Id") == id))
            id = "rIdDocxProperties" + idSuffix++;
        links.Add(new XElement(PkgRel + "Relationship",
            new XAttribute("Id", id), new XAttribute("Type", relationType), new XAttribute("Target", path)));

        var types = contentTypes.Root!;
        types.Elements(Ct + "Override")
            .Where(el => string.Equals(NormalizeTarget((string?)el.Attribute("PartName")), path, StringComparison.OrdinalIgnoreCase))
            .Remove();
        types.Add(new XElement(Ct + "Override",
            new XAttribute("PartName", "/" + path), new XAttribute("ContentType", contentType)));
        return path;
    }

    /// <summary>Updates XML author and initials attributes and normalizes modern comment-person entries.</summary>
    private static bool RewriteWordAttribution(XDocument doc, string revisionAuthor)
    {
        bool changed = false;
        var authors = doc.Root!.DescendantsAndSelf().Attributes().Where(attr =>
        {
            XName name = attr.Name;
            return (name.Namespace == W || name.Namespace == Ws || name.Namespace == W15)
                && (name.LocalName == "author" || name.LocalName == "initials");
        });
        foreach (var attr in authors)
        {
            if (attr.Value == revisionAuthor) continue;
            attr.Value = revisionAuthor;
            changed = true;
        }

        foreach (var people in doc.Root.DescendantsAndSelf(W15 + "people"))
        {
            var list = people.Elements(W15 + "person").ToList();
            if (list.Count == 0) continue;
            var first = list[0];
            if ((string?)first.Attribute(W15 + "author") != revisionAuthor)
            {
                first.SetAttributeValue(W15 + "author", revisionAuthor);
                changed = true;
            }
            // An old directory ID must not remain associated with the replacement name.
            var oldIdentities = first.Elements(W15 + "presenceInfo").ToList();
            if (oldIdentities.Count > 0)
            {
                oldIdentities.Remove();
                changed = true;
            }
            if (list.Count > 1)
            {
                list.Skip(1).Remove();
                changed = true;
            }
        }
        return changed;
    }

    /// <summary>Copies a part bounded by its manifest length, rejecting truncated or oversized data.</summary>
    private static void CopyExactly(Stream source, Stream target, long length, byte[] buffer)
    {
        while (length > 0)
        {
            int count = source.Read(buffer, 0, (int)Math.Min(length, buffer.Length));
            if (count == 0)
                throw new InvalidDataException("DOCX 内部数据不完整。");
            target.Write(buffer, 0, count);
            length -= count;
        }
        if (source.ReadByte() != -1)
            throw new InvalidDataException("DOCX 内部数据长度不一致。");
    }

    /// <summary>Reads XML without external entity resolution or unbounded document expansion.</summary>
    private static XDocument LoadXml(ZipArchiveEntry entry)
    {
        if (entry.Length > MaxXmlBytes)
            throw new InvalidDataException("DOCX 内部 XML 超过 64 MB。");
        if (entry.Length == 0)
            throw new InvalidDataException("DOCX 内部 XML 为空。");
        using var stream = entry.Open();
        using var reader = XmlReader.Create(stream, new XmlReaderSettings {
            DtdProcessing = DtdProcessing.Prohibit,
            XmlResolver = null,
            MaxCharactersInDocument = MaxXmlBytes,
        });
        try
        {
            return XDocument.Load(reader, LoadOptions.PreserveWhitespace);
        }
        catch (XmlException error)
        {
            throw new InvalidDataException("DOCX 内部 XML 格式无效。", error);
        }
    }

    /// <summary>Loads a mandatory XML part and verifies its root element.</summary>
    private static XDocument LoadRequired(Dictionary<string, ZipArchiveEntry> entries, string path, XName root)
    {
        if (!entries.TryGetValue(path, out ZipArchiveEntry? entry))
            throw new InvalidDataException("缺少所需的 DOCX 文件属性或包结构。");
        XDocument result = LoadXml(entry);
        if (result.Root?.Name != root)
            throw new InvalidDataException("DOCX 文件属性或包结构不正确。");
        return result;
    }

    /// <summary>Saves a changed XML part using UTF-8 while retaining package file attributes.</summary>
    private static void SaveXml(ZipArchive result, string name, XDocument xml, ZipArchiveEntry? original)
    {
        var entry = result.CreateEntry(name, CompressionLevel.Optimal);
        if (original is not null)
        {
            entry.LastWriteTime = original.LastWriteTime;
            entry.ExternalAttributes = original.ExternalAttributes;
        }
        using var stream = entry.Open();
        using var writer = XmlWriter.Create(stream, new XmlWriterSettings { Encoding = new UTF8Encoding(false) });
        xml.Save(writer);
    }

    /// <summary>Finds one internal package relationship of the requested types.</summary>
    private static string? ResolveRelationship(List<XElement> rels, Dictionary<string, ZipArchiveEntry> entries, params string[] types)
    {
        var matches = rels.Where(rel => types.Contains((string?)rel.Attribute("Type"), StringComparer.Ordinal)).ToList();
        if (matches.Count == 0) return null;
        if (matches.Count != 1 || string.Equals((string?)matches[0].Attribute("TargetMode"), "External", StringComparison.OrdinalIgnoreCase))
            throw new InvalidDataException("DOCX 的内部关系无效。");
        string? target = NormalizeTarget((string?)matches[0].Attribute("Target"));
        if (target is not null)
        {
            if (entries.TryGetValue(target, out var entry))
                return entry.FullName;
            string decoded = Uri.UnescapeDataString(target);
            if (IsPackagePath(decoded) && entries.TryGetValue(decoded, out entry))
                return entry.FullName;
        }
        throw new InvalidDataException("DOCX 内部关系指向的项目不存在。");
    }

    /// <summary>Converts an OPC relationship target to a safe ZIP entry name.</summary>
    private static string? NormalizeTarget(string? value)
    {
        if (value is null || value.Length == 0 || value.IndexOfAny(new[] {'#', '?'}) >= 0) return null;
        string normalized = value.StartsWith("/", StringComparison.Ordinal) ? value.Substring(1) : value;
        if (normalized.StartsWith("./", StringComparison.Ordinal))
            normalized = normalized.Substring(2);
        return IsPackagePath(normalized) ? normalized : null;
    }

    /// <summary>Rejects ambiguous internal part paths without extracting ZIP entries to disk.</summary>
    private static bool IsPackagePath(string name)
    {
        if (name.Length == 0 || name.StartsWith("/", StringComparison.Ordinal) || name.IndexOfAny(new[] {'\\', ':', '\0'}) >= 0)
            return false;
        return name.TrimEnd('/').Split('/').All(seg => seg.Length > 0 && seg != "." && seg != "..");
    }

    /// <summary>Returns the configured value for a recognized person property, including a deliberately blank name.</summary>
    private static string? PersonValue(string? name, PersonnelSettings personnel)
    {
        if (name is null) return null;
        string key = new string(name.Where(char.IsLetterOrDigit).ToArray()).ToLowerInvariant();
        return key switch
        {
            "author" or "authorname" or "authors" or "creator" or "creators" or "createdby"
                or "作者" or "创作者" or "创建者" or "编写人" => personnel.Author,
            "lastauthor" or "lastsavedby" or "lastmodifiedby" or "modifiedby"
                or "修改者" or "最后修改者" or "最后保存者" or "最后一次保存者" => personnel.LastSavedBy,
            "manager" or "负责人" => personnel.Manager,
            "commentauthor" or "commenter" or "revisionauthor" or "批注作者" or "修订作者" => personnel.RevisionAuthor,
            "contributor" or "contributors" or "reviewer" or "reviewers" or "editor" or "editors" or "approver" or "owner"
                or "贡献者" or "编辑" or "编辑者" or "审核人" or "审阅者" => personnel.Other,
            _ => null,
        };
    }
    /// <summary>Sets one OPC property and coalesces duplicate elements of the same name.</summary>
    private static XElement SetValue(XElement parent, XName name, string value)
    {
        var nodes = parent.Elements(name).ToList();
        var first = nodes.FirstOrDefault();
        if (first is null)
        {
            first = new XElement(name);
            parent.Add(first);
        }
        else
        {
            nodes.Skip(1).Remove();
        }
        first.SetValue(value);
        return first;
    }

    /// <summary>Stores a Word core date as W3CDTF with the same UTC instant as the Windows file.</summary>
    private static void SetCoreTime(XElement core, string name, DateTimeOffset time)
    {
        var element = SetValue(core, Dcterms + name, time.UtcDateTime.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", CultureInfo.InvariantCulture));
        element.SetAttributeValue(Xsi + "type", "dcterms:W3CDTF");
    }

    /// <summary>Writes native timestamps in order, setting access time after all content I/O.</summary>
    private static void ApplyAndVerifyTimes(string path, FileTimes times)
    {
        File.SetCreationTimeUtc(path, times.Created.UtcDateTime);
        File.SetLastWriteTimeUtc(path, times.Modified.UtcDateTime);
        File.SetLastAccessTimeUtc(path, times.Accessed.UtcDateTime);
        VerifyTimes(path, times);
    }

    /// <summary>Reads Windows attributes without opening or changing the document contents.</summary>
    private static void VerifyTimes(string path, FileTimes times)
    {
        if (File.GetCreationTimeUtc(path) != times.Created.UtcDateTime ||
            File.GetLastWriteTimeUtc(path) != times.Modified.UtcDateTime ||
            File.GetLastAccessTimeUtc(path) != times.Accessed.UtcDateTime)
            throw new IOException("目标磁盘未能保留三项时间。请选择本地 NTFS 磁盘上的输出目录。");
    }
}
