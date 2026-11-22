using System.IO;
using System.IO.Compression;
using System.Xml.Linq;
using OfficeAiChat.Core.Abstractions;

namespace OfficeAiChat.Adapters.Media;

/// <summary>
/// Extracts embedded images from Word Flat OPC XML (<c>Range.WordOpenXML</c>) and saved <c>.xlsx</c>
/// packages without touching the Windows Clipboard or mutating the open document.
/// </summary>
public static class OpenXmlImageExtractor
{
    private static readonly XNamespace PkgNs = "http://schemas.microsoft.com/office/2006/xmlPackage";
    private static readonly XNamespace RelsNs = "http://schemas.openxmlformats.org/package/2006/relationships";
    private static readonly XNamespace MainNs = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private static readonly XNamespace RelNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static readonly XNamespace XdrNs = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
    private static readonly XNamespace ANs = "http://schemas.openxmlformats.org/drawingml/2006/main";

    public static IReadOnlyList<OfficeImagePayload> ExtractFromWordOpenXml(
        string? wordOpenXml,
        string idPrefix,
        string labelPrefix,
        int maxImages = 4)
    {
        if (string.IsNullOrWhiteSpace(wordOpenXml) || maxImages <= 0)
        {
            return [];
        }

        var results = new List<OfficeImagePayload>();
        try
        {
            var doc = XDocument.Parse(wordOpenXml, LoadOptions.None);
            var parts = doc.Descendants(PkgNs + "part");
            var idx = 0;
            foreach (var part in parts)
            {
                if (results.Count >= maxImages)
                {
                    break;
                }

                var name = part.Attribute(PkgNs + "name")?.Value ?? part.Attribute("name")?.Value ?? string.Empty;
                var contentType = part.Attribute(PkgNs + "contentType")?.Value ?? part.Attribute("contentType")?.Value ?? string.Empty;
                if (!name.StartsWith("/word/media/", StringComparison.OrdinalIgnoreCase) &&
                    !contentType.StartsWith("image/", StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }

                var binaryData = part.Element(PkgNs + "binaryData")?.Value;
                if (string.IsNullOrWhiteSpace(binaryData))
                {
                    continue;
                }

                idx++;
                byte[] rawBytes;
                try
                {
                    rawBytes = Convert.FromBase64String(binaryData.Trim());
                }
                catch
                {
                    continue;
                }

                var fileName = Path.GetFileName(name);
                var label = string.IsNullOrWhiteSpace(fileName) ? $"{labelPrefix} #{idx}" : $"{labelPrefix} ({fileName})";
                var normalized = OfficeImageNormalizer.NormalizeBytes(
                    rawBytes,
                    string.IsNullOrWhiteSpace(contentType) ? GuessMimeFromName(name) : contentType,
                    $"{idPrefix}:{idx}",
                    label,
                    "WordOpenXML");
                if (normalized is not null)
                {
                    results.Add(normalized);
                }
            }
        }
        catch
        {
            // Malformed or partial XML; callers can fall back to page rendering.
        }

        return results;
    }

    public static IReadOnlyList<OfficeImagePayload> ExtractFromXlsxFile(
        string? xlsxPath,
        string? targetSheetName = null,
        string? targetShapeName = null,
        int maxImages = 4)
    {
        if (string.IsNullOrWhiteSpace(xlsxPath) || !File.Exists(xlsxPath) || maxImages <= 0)
        {
            return [];
        }

        var results = new List<OfficeImagePayload>();
        try
        {
            using var fs = new FileStream(xlsxPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
            using var zip = new ZipArchive(fs, ZipArchiveMode.Read, leaveOpen: false);

            var wbDoc = ReadXmlEntry(zip, "xl/workbook.xml");
            var wbRels = ReadRels(zip, "xl/_rels/workbook.xml.rels");
            if (wbDoc is null)
            {
                return [];
            }

            var sheets = wbDoc.Descendants(MainNs + "sheet")
                .Select(s => (
                    Name: s.Attribute("name")?.Value ?? string.Empty,
                    RelId: s.Attribute(RelNs + "id")?.Value ?? string.Empty))
                .Where(s => !string.IsNullOrEmpty(s.Name) && !string.IsNullOrEmpty(s.RelId))
                .ToList();

            foreach (var sheet in sheets)
            {
                if (results.Count >= maxImages)
                {
                    break;
                }

                if (!string.IsNullOrWhiteSpace(targetSheetName) &&
                    !string.Equals(sheet.Name, targetSheetName, StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }

                if (!wbRels.TryGetValue(sheet.RelId, out var sheetTarget))
                {
                    continue;
                }

                var sheetEntryPath = ResolveZipTarget("xl/workbook.xml", sheetTarget);
                var sheetDoc = ReadXmlEntry(zip, sheetEntryPath);
                if (sheetDoc is null)
                {
                    continue;
                }

                var sheetRelsPath = RelsPathFor(sheetEntryPath);
                var sheetRels = ReadRels(zip, sheetRelsPath);

                foreach (var drawingEl in sheetDoc.Descendants(MainNs + "drawing"))
                {
                    if (results.Count >= maxImages)
                    {
                        break;
                    }

                    var dRelId = drawingEl.Attribute(RelNs + "id")?.Value;
                    if (string.IsNullOrWhiteSpace(dRelId) || !sheetRels.TryGetValue(dRelId, out var drawingTarget))
                    {
                        continue;
                    }

                    var drawingPath = ResolveZipTarget(sheetEntryPath, drawingTarget);
                    var drawingDoc = ReadXmlEntry(zip, drawingPath);
                    if (drawingDoc is null)
                    {
                        continue;
                    }

                    var drawingRels = ReadRels(zip, RelsPathFor(drawingPath));
                    foreach (var pic in drawingDoc.Descendants(XdrNs + "pic"))
                    {
                        if (results.Count >= maxImages)
                        {
                            break;
                        }

                        var cNvPr = pic.Descendants(XdrNs + "cNvPr").FirstOrDefault();
                        var picName = cNvPr?.Attribute("name")?.Value ?? string.Empty;
                        var picDescr = cNvPr?.Attribute("descr")?.Value ?? string.Empty;
                        if (!string.IsNullOrWhiteSpace(targetShapeName) &&
                            !string.Equals(picName, targetShapeName, StringComparison.OrdinalIgnoreCase))
                        {
                            continue;
                        }

                        var blip = pic.Descendants(ANs + "blip").FirstOrDefault();
                        var embedId = blip?.Attribute(RelNs + "embed")?.Value;
                        if (string.IsNullOrWhiteSpace(embedId) || !drawingRels.TryGetValue(embedId, out var mediaTarget))
                        {
                            continue;
                        }

                        var mediaPath = ResolveZipTarget(drawingPath, mediaTarget);
                        var bytes = ReadBinaryEntry(zip, mediaPath);
                        if (bytes is null)
                        {
                            continue;
                        }

                        var label = !string.IsNullOrWhiteSpace(picName) ? picName : Path.GetFileName(mediaPath);
                        if (!string.IsNullOrWhiteSpace(picDescr))
                        {
                            label = $"{label} ({picDescr})";
                        }

                        var payload = OfficeImageNormalizer.NormalizeBytes(
                            bytes,
                            GuessMimeFromName(mediaPath),
                            $"shape:{sheet.Name}:{picName}",
                            label,
                            "XlsxDrawing");
                        if (payload is not null)
                        {
                            results.Add(payload);
                        }
                    }
                }
            }

            // Excel 365 Picture-in-Cell (richData) when no drawing matched and no specific shape name was requested.
            if (results.Count == 0 && string.IsNullOrWhiteSpace(targetShapeName))
            {
                var richRelDoc = ReadXmlEntry(zip, "xl/richData/richValueRel.xml");
                var richRels = ReadRels(zip, "xl/richData/_rels/richValueRel.xml.rels");
                if (richRelDoc is not null)
                {
                    var idx = 0;
                    foreach (var relEl in richRelDoc.Descendants().Where(e => e.Name.LocalName == "rel"))
                    {
                        if (results.Count >= maxImages)
                        {
                            break;
                        }

                        var rId = relEl.Attribute(RelNs + "id")?.Value;
                        if (string.IsNullOrWhiteSpace(rId) || !richRels.TryGetValue(rId, out var target))
                        {
                            continue;
                        }

                        var mediaPath = ResolveZipTarget("xl/richData/richValueRel.xml", target);
                        var bytes = ReadBinaryEntry(zip, mediaPath);
                        if (bytes is null)
                        {
                            continue;
                        }

                        idx++;
                        var payload = OfficeImageNormalizer.NormalizeBytes(
                            bytes,
                            GuessMimeFromName(mediaPath),
                            $"richcell:{idx}",
                            Path.GetFileName(mediaPath),
                            "XlsxPictureInCell");
                        if (payload is not null)
                        {
                            results.Add(payload);
                        }
                    }
                }
            }
        }
        catch
        {
            // Locked or non-OpenXML workbook (e.g. .xls/.xlsb); COM fallback handles it.
        }

        return results;
    }

    private static XDocument? ReadXmlEntry(ZipArchive zip, string entryPath)
    {
        var entry = FindEntry(zip, entryPath);
        if (entry is null)
        {
            return null;
        }

        using var stream = entry.Open();
        return XDocument.Load(stream, LoadOptions.None);
    }

    private static byte[]? ReadBinaryEntry(ZipArchive zip, string entryPath)
    {
        var entry = FindEntry(zip, entryPath);
        if (entry is null || entry.Length <= 0 || entry.Length > OfficeImageNormalizer.MaxInputBytes)
        {
            return null;
        }

        using var stream = entry.Open();
        using var ms = new MemoryStream();
        stream.CopyTo(ms);
        return ms.ToArray();
    }

    private static ZipArchiveEntry? FindEntry(ZipArchive zip, string entryPath)
    {
        var normalized = entryPath.Replace('\\', '/').TrimStart('/');
        return zip.GetEntry(normalized)
               ?? zip.Entries.FirstOrDefault(e => string.Equals(e.FullName.Replace('\\', '/'), normalized, StringComparison.OrdinalIgnoreCase));
    }

    private static Dictionary<string, string> ReadRels(ZipArchive zip, string relsPath)
    {
        var map = new Dictionary<string, string>(StringComparer.Ordinal);
        var doc = ReadXmlEntry(zip, relsPath);
        if (doc is null)
        {
            return map;
        }

        foreach (var rel in doc.Descendants(RelsNs + "Relationship"))
        {
            var id = rel.Attribute("Id")?.Value;
            var target = rel.Attribute("Target")?.Value;
            if (!string.IsNullOrWhiteSpace(id) && !string.IsNullOrWhiteSpace(target))
            {
                map[id] = target;
            }
        }

        return map;
    }

    private static string RelsPathFor(string partPath)
    {
        var normalized = partPath.Replace('\\', '/').TrimStart('/');
        var slash = normalized.LastIndexOf('/');
        if (slash < 0)
        {
            return $"_rels/{normalized}.rels";
        }

        var dir = normalized[..slash];
        var file = normalized[(slash + 1)..];
        return $"{dir}/_rels/{file}.rels";
    }

    private static string ResolveZipTarget(string sourcePartPath, string target)
    {
        var cleanTarget = target.Replace('\\', '/');
        if (cleanTarget.StartsWith('/'))
        {
            return cleanTarget.TrimStart('/');
        }

        var normalizedSource = sourcePartPath.Replace('\\', '/').TrimStart('/');
        var slash = normalizedSource.LastIndexOf('/');
        var baseDir = slash >= 0 ? normalizedSource[..slash] : string.Empty;

        var segments = new List<string>(
            baseDir.Split('/', StringSplitOptions.RemoveEmptyEntries));
        foreach (var part in cleanTarget.Split('/', StringSplitOptions.RemoveEmptyEntries))
        {
            if (part == ".")
            {
                continue;
            }

            if (part == "..")
            {
                if (segments.Count > 0)
                {
                    segments.RemoveAt(segments.Count - 1);
                }

                continue;
            }

            segments.Add(part);
        }

        return string.Join('/', segments);
    }

    private static string? GuessMimeFromName(string path) => Path.GetExtension(path).ToLowerInvariant() switch
    {
        ".png" => "image/png",
        ".jpg" or ".jpeg" => "image/jpeg",
        ".webp" => "image/webp",
        ".gif" => "image/gif",
        ".bmp" => "image/bmp",
        ".emf" => "image/x-emf",
        ".wmf" => "image/x-wmf",
        _ => null
    };
}
