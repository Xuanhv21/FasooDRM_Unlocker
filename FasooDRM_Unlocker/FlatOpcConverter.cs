using System.IO;
using System.IO.Compression;
using System.Security;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;

namespace FasooDRM_Unlocker;

/// <summary>
/// Word exposes a DRM-free copy of the document through Document.WordOpenXML,
/// as one flat XML package. This class turns that flat package back into a
/// normal .docx/.docm zip that Word can open.
/// </summary>
public static class FlatOpcConverter
{
    private const string PkgNs = "http://schemas.microsoft.com/office/2006/xmlPackage";

    private sealed record Part(string Name, string ContentType, string Compression, string? Xml, string? Binary);

    public static string ConvertToPackage(string flatXml, string outPath)
    {
        if (string.IsNullOrWhiteSpace(flatXml))
            throw new InvalidDataException("WordOpenXML trả về nội dung rỗng.");

        var document = new XmlDocument { PreserveWhitespace = true, XmlResolver = null };
        document.LoadXml(flatXml);

        var ns = new XmlNamespaceManager(document.NameTable);
        ns.AddNamespace("pkg", PkgNs);

        XmlNodeList? nodes = document.SelectNodes("/pkg:package/pkg:part", ns);
        if (nodes is null || nodes.Count == 0)
            throw new InvalidDataException("Không tìm thấy gói tài liệu trong WordOpenXML.");

        var parts = new List<Part>(nodes.Count);
        foreach (XmlNode node in nodes)
        {
            string name = node.Attributes?["name", PkgNs]?.Value ?? "";
            if (string.IsNullOrEmpty(name)) continue;

            string contentType = node.Attributes?["contentType", PkgNs]?.Value ?? "";
            string compression = node.Attributes?["compression", PkgNs]?.Value ?? "";

            XmlNode? xmlData = node.SelectSingleNode("pkg:xmlData", ns);
            XmlNode? binaryData = node.SelectSingleNode("pkg:binaryData", ns);

            if (xmlData is not null)
                parts.Add(new Part(name, contentType, compression, xmlData.InnerXml, null));
            else if (binaryData is not null)
                parts.Add(new Part(name, contentType, compression, null, binaryData.InnerText));
        }

        if (parts.Count == 0)
            throw new InvalidDataException("Gói WordOpenXML không có phần nội dung nào.");

        bool hasVba = parts.Any(p => p.Name.EndsWith("vbaProject.bin", StringComparison.OrdinalIgnoreCase));
        string extension = DetectExtension(parts, hasVba);

        // Word usually leaves [Content_Types].xml out of the flat package.
        Part? existingTypes = parts.FirstOrDefault(
            p => p.Name.Equals("/[Content_Types].xml", StringComparison.OrdinalIgnoreCase));

        string contentTypes = existingTypes?.Xml ?? BuildContentTypes(parts, hasVba);

        using var file = new FileStream(outPath, FileMode.Create, FileAccess.Write, FileShare.None);
        using var zip = new ZipArchive(file, ZipArchiveMode.Create);

        if (existingTypes is null)
            WriteEntry(zip, "[Content_Types].xml", Encoding.UTF8.GetBytes(contentTypes), CompressionLevel.Optimal);

        foreach (Part part in parts)
        {
            if (part.Name.Equals("/[Content_Types].xml", StringComparison.OrdinalIgnoreCase))
                continue;

            string entryName = part.Name.TrimStart('/');

            if (part.Xml is not null)
            {
                string xml = part.Xml;
                if (!xml.TrimStart().StartsWith("<?xml", StringComparison.OrdinalIgnoreCase))
                    xml = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n" + xml;

                WriteEntry(zip, entryName, Encoding.UTF8.GetBytes(xml), ZipCompression(part.Compression));
            }
            else if (part.Binary is not null)
            {
                byte[] bytes = Convert.FromBase64String(Regex.Replace(part.Binary, @"\s+", ""));
                WriteEntry(zip, entryName, bytes, ZipCompression(part.Compression));
            }
        }

        return extension;
    }

    private static string DetectExtension(List<Part> parts, bool hasVba)
    {
        Part? main = parts.FirstOrDefault(
                          p => p.Name.Equals("/word/document.xml", StringComparison.OrdinalIgnoreCase))
                      ?? parts.FirstOrDefault(
                          p => p.ContentType.Contains("wordprocessingml", StringComparison.OrdinalIgnoreCase)
                               && p.ContentType.Contains("main", StringComparison.OrdinalIgnoreCase));

        string type = main?.ContentType ?? "";
        bool macro = type.Contains("macroEnabled", StringComparison.OrdinalIgnoreCase) && hasVba;
        bool template = type.Contains("template", StringComparison.OrdinalIgnoreCase);

        if (macro && template) return ".dotm";
        if (macro) return ".docm";
        if (template) return ".dotx";
        return ".docx";
    }

    private static string BuildContentTypes(List<Part> parts, bool hasVba)
    {
        var sb = new StringBuilder(2048);
        sb.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n");
        sb.Append("<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">");
        sb.Append("<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>");
        sb.Append("<Default Extension=\"xml\" ContentType=\"application/xml\"/>");
        sb.Append("<Default Extension=\"bin\" ContentType=\"application/vnd.openxmlformats-officedocument.oleObject\"/>");

        foreach (Part part in parts)
        {
            if (part.Name.Equals("/[Content_Types].xml", StringComparison.OrdinalIgnoreCase)) continue;
            if (part.Name.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)) continue;

            string type = part.ContentType;
            if (string.IsNullOrEmpty(type)) continue;

            // A macro-enabled document without a VBA project would make Word repair
            // the file, so declare the plain document type in that case.
            if (!hasVba && type.Contains("macroEnabled", StringComparison.OrdinalIgnoreCase))
            {
                if (type.Contains("wordprocessingml.document", StringComparison.OrdinalIgnoreCase))
                    type = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml";
                else if (type.Contains("wordprocessingml.template", StringComparison.OrdinalIgnoreCase))
                    type = "application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml";
            }

            sb.Append("<Override PartName=\"")
              .Append(SecurityElement.Escape(part.Name))
              .Append("\" ContentType=\"")
              .Append(SecurityElement.Escape(type))
              .Append("\"/>");
        }

        sb.Append("</Types>");
        return sb.ToString();
    }

    private static CompressionLevel ZipCompression(string value)
    {
        return string.Equals(value, "store", StringComparison.OrdinalIgnoreCase)
            ? CompressionLevel.NoCompression
            : CompressionLevel.Optimal;
    }

    private static void WriteEntry(ZipArchive zip, string name, byte[] data, CompressionLevel level)
    {
        ZipArchiveEntry entry = zip.CreateEntry(name, level);
        using Stream stream = entry.Open();
        stream.Write(data, 0, data.Length);
    }
}
