using System.Collections.Concurrent;
using System.IO.Compression;
using System.Text;
using System.Xml;

namespace OfficeAiChat.Core.Documents;

/// <summary>A heading of the document: outline level 1–9, its text, and its paragraph number as Word counts it.</summary>
public sealed record WordIndexHeading(int Level, string Text, int ParagraphNumber);

public sealed record WordIndexParagraph(int ParagraphNumber, string Text);

public sealed record WordIndexTable(int Number, int Rows, int Columns, bool HasMergedCells, IReadOnlyList<IReadOnlyList<string>> SampleRows);

public sealed record WordIndexChart(int Number, string? Title, bool LinkedToExternalFile);

/// <summary>
/// Structure of a saved .docx read straight from the file (DOC/large-document-performance-process.md, phase 3):
/// headings, the first paragraphs, table samples, counts of pictures / charts / comments / revisions — on a background
/// thread, without a single COM call, so a large document costs Word nothing. Only valid while the open document
/// has no unsaved changes (the caller checks Document.Saved).
/// Paragraph numbers follow Word's Paragraphs collection: every paragraph, including those in table cells, plus one
/// end-of-row mark per table row.
/// </summary>
public sealed class WordPackageIndex
{
    public const int MaxHeadings = 300;
    public const int MaxLeadingParagraphs = 15;
    public const int MaxTables = 6;
    public const int SampleRowCount = 3;
    public const int SampleColumnCount = 10;
    private const int MaxStoredTextChars = 300;

    public int ParagraphCount { get; private set; }
    public int TableCount { get; private set; }
    public int PictureCount { get; private set; }
    public int ChartCount => Charts.Count;
    public int CommentCount { get; private set; }
    public int RevisionCount { get; private set; }
    public int? PageCount { get; private set; }
    public int? WordCount { get; private set; }
    public List<WordIndexHeading> Headings { get; } = [];
    public List<WordIndexParagraph> LeadingParagraphs { get; } = [];
    public List<WordIndexTable> Tables { get; } = [];
    public List<WordIndexChart> Charts { get; } = [];
    public int HeadingsSkipped { get; private set; }

    private static readonly ConcurrentDictionary<string, (DateTime WriteTime, long Length, WordPackageIndex Index)> Cache =
        new(StringComparer.OrdinalIgnoreCase);

    /// <summary>
    /// The index of <paramref name="path"/>, from the cache when the file has not changed since it was read.
    /// Null when the file cannot be read as a .docx (missing, not OOXML, locked exclusively, damaged).
    /// </summary>
    public static WordPackageIndex? TryGet(string path)
    {
        try
        {
            var info = new FileInfo(path);
            if (!info.Exists || !string.Equals(info.Extension, ".docx", StringComparison.OrdinalIgnoreCase) &&
                !string.Equals(info.Extension, ".docm", StringComparison.OrdinalIgnoreCase))
            {
                return null;
            }

            if (Cache.TryGetValue(path, out var hit) && hit.WriteTime == info.LastWriteTimeUtc && hit.Length == info.Length)
            {
                return hit.Index;
            }

            WordPackageIndex index;
            using (var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
            {
                index = Read(stream);
            }

            Cache[path] = (info.LastWriteTimeUtc, info.Length, index);
            return index;
        }
        catch
        {
            return null;
        }
    }

    public static WordPackageIndex Read(Stream docx)
    {
        using var zip = new ZipArchive(docx, ZipArchiveMode.Read, leaveOpen: true);
        var index = new WordPackageIndex();
        var styles = ReadStyleOutlineLevels(zip);
        var chartTargets = ReadDocumentChartTargets(zip);
        index.ReadDocument(zip, styles, chartTargets);
        index.ReadAppProperties(zip);
        index.CommentCount = CountElements(zip, "word/comments.xml", "comment");
        return index;
    }

    // ------------------------------------------------------------------ document.xml

    private const string W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private const string R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private const string C = "http://schemas.openxmlformats.org/drawingml/2006/chart";

    private sealed class TableState
    {
        public int Rows;
        public int Columns;
        public int CurrentRowColumns;
        public bool Merged;
        public List<List<string>> Sample = [];
        public List<string>? CurrentRow;
        public StringBuilder? CellText;
    }

    private void ReadDocument(ZipArchive zip, Dictionary<string, int> styleLevels, Dictionary<string, string> chartTargets)
    {
        var entry = zip.GetEntry("word/document.xml");
        if (entry is null)
        {
            return;
        }

        using var stream = entry.Open();
        using var reader = XmlReader.Create(stream, new XmlReaderSettings { IgnoreWhitespace = false, DtdProcessing = DtdProcessing.Prohibit });

        var tables = new Stack<TableState>();
        var paragraph = new StringBuilder();
        var inParagraph = false;
        var inParagraphProps = false;
        var inText = false;
        string? paragraphStyle = null;
        int directLevel = -1;
        var inDeleted = 0;

        while (reader.Read())
        {
            if (reader.NodeType == XmlNodeType.Element)
            {
                var ns = reader.NamespaceURI;
                var name = reader.LocalName;
                var empty = reader.IsEmptyElement;
                if (ns == W)
                {
                    switch (name)
                    {
                        case "tbl":
                            tables.Push(new TableState());
                            if (tables.Count == 1)
                            {
                                TableCount++;
                            }

                            break;
                        case "tr" when tables.Count > 0:
                        {
                            var t = tables.Peek();
                            t.Rows++;
                            t.CurrentRowColumns = 0;
                            t.CurrentRow = tables.Count == 1 && t.Sample.Count < SampleRowCount ? [] : null;
                            break;
                        }

                        case "tc" when tables.Count > 0:
                        {
                            var t = tables.Peek();
                            if (tables.Count == 1 && t.CurrentRow is not null)
                            {
                                t.CellText = new StringBuilder();
                            }

                            t.CurrentRowColumns++;
                            break;
                        }

                        case "gridSpan" when tables.Count > 0:
                        {
                            var span = ReadIntAttribute(reader, "val") ?? 1;
                            var t = tables.Peek();
                            t.CurrentRowColumns += Math.Max(0, span - 1);
                            t.Merged |= span > 1;
                            break;
                        }

                        case "vMerge" when tables.Count > 0:
                            tables.Peek().Merged = true;
                            break;
                        case "p":
                            inParagraph = true;
                            paragraph.Clear();
                            paragraphStyle = null;
                            directLevel = -1;
                            if (empty)
                            {
                                EndParagraph(tables, paragraph, null, -1, styleLevels);
                                inParagraph = false;
                            }

                            break;
                        case "pPr" when inParagraph:
                            inParagraphProps = !empty;
                            break;
                        case "pStyle" when inParagraphProps:
                            paragraphStyle = reader.GetAttribute("val", W);
                            break;
                        case "outlineLvl" when inParagraphProps:
                            directLevel = ReadIntAttribute(reader, "val") ?? -1;
                            break;
                        case "t" when inParagraph && inDeleted == 0 && !empty:
                            inText = true;
                            break;
                        case "tab" when inParagraph && !inParagraphProps:
                            paragraph.Append(' ');
                            break;
                        case "ins":
                            RevisionCount++;
                            break;
                        case "del":
                            RevisionCount++;
                            if (!empty) inDeleted++;
                            break;
                        case "moveFrom":
                        case "moveTo":
                            RevisionCount++;
                            break;
                    }
                }
                else if (name is "inline" or "anchor" && ns == "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing")
                {
                    PictureCount++;
                }
                else if (name == "chart" && ns == C)
                {
                    PictureCount--; // the drawing holding it is a chart, not a picture
                    var rid = reader.GetAttribute("id", R);
                    string? target = null;
                    if (rid is not null) chartTargets.TryGetValue(rid, out target);
                    var (title, linked) = target is null ? (null, false) : ReadChart(zip, target);
                    Charts.Add(new WordIndexChart(Charts.Count + 1, title, linked));
                }
            }
            else if (inText && reader.NodeType is XmlNodeType.Text or XmlNodeType.SignificantWhitespace or XmlNodeType.Whitespace or XmlNodeType.CDATA)
            {
                paragraph.Append(reader.Value);
            }
            else if (reader.NodeType == XmlNodeType.EndElement && reader.NamespaceURI == W)
            {
                switch (reader.LocalName)
                {
                    case "t":
                        inText = false;
                        break;
                    case "pPr":
                        inParagraphProps = false;
                        break;
                    case "p":
                        if (inParagraph)
                        {
                            EndParagraph(tables, paragraph, paragraphStyle, directLevel, styleLevels);
                            inParagraph = false;
                        }

                        break;
                    case "del":
                        if (inDeleted > 0) inDeleted--;
                        break;
                    case "tc" when tables.Count > 0:
                    {
                        var t = tables.Peek();
                        if (t.CellText is not null && t.CurrentRow is not null)
                        {
                            if (t.CurrentRow.Count < SampleColumnCount)
                            {
                                var text = t.CellText.ToString().Trim();
                                t.CurrentRow.Add(text.Length > 80 ? text[..80] + "…" : text);
                            }

                            t.CellText = null;
                        }

                        break;
                    }

                    case "tr" when tables.Count > 0:
                    {
                        var t = tables.Peek();
                        ParagraphCount++; // Word counts one end-of-row mark per row
                        t.Columns = Math.Max(t.Columns, t.CurrentRowColumns);
                        if (t.CurrentRow is not null)
                        {
                            t.Sample.Add(t.CurrentRow);
                            t.CurrentRow = null;
                        }

                        break;
                    }

                    case "tbl" when tables.Count > 0:
                    {
                        var t = tables.Pop();
                        if (tables.Count == 0 && Tables.Count < MaxTables)
                        {
                            Tables.Add(new WordIndexTable(TableCount, t.Rows, t.Columns, t.Merged, t.Sample.Select(r => (IReadOnlyList<string>)r).ToList()));
                        }

                        break;
                    }
                }
            }
        }
    }

    private void EndParagraph(Stack<TableState> tables, StringBuilder paragraph, string? style, int directLevel, Dictionary<string, int> styleLevels)
    {
        ParagraphCount++;
        var text = paragraph.ToString();
        if (tables.Count > 0)
        {
            var t = tables.Peek();
            if (t.CellText is not null)
            {
                if (t.CellText.Length > 0) t.CellText.Append(' ');
                t.CellText.Append(text);
            }

            return; // headings and leading paragraphs are taken from body text only
        }

        var trimmed = text.Trim();
        if (trimmed.Length == 0)
        {
            return;
        }

        var stored = trimmed.Length > MaxStoredTextChars ? trimmed[..MaxStoredTextChars] + "…" : trimmed;
        var level = directLevel >= 0 ? directLevel : style is not null && styleLevels.TryGetValue(style, out var l) ? l : -1;
        if (level is >= 0 and <= 8)
        {
            if (Headings.Count < MaxHeadings)
            {
                Headings.Add(new WordIndexHeading(level + 1, stored, ParagraphCount));
            }
            else
            {
                HeadingsSkipped++;
            }
        }
        else if (LeadingParagraphs.Count < MaxLeadingParagraphs)
        {
            LeadingParagraphs.Add(new WordIndexParagraph(ParagraphCount, stored));
        }
    }

    // ------------------------------------------------------------------ other parts

    /// <summary>styleId → outline level (0-based), following basedOn; "heading N" names count even without w:outlineLvl.</summary>
    private static Dictionary<string, int> ReadStyleOutlineLevels(ZipArchive zip)
    {
        var direct = new Dictionary<string, int>(StringComparer.Ordinal);
        var basedOn = new Dictionary<string, string>(StringComparer.Ordinal);
        var entry = zip.GetEntry("word/styles.xml");
        if (entry is not null)
        {
            using var stream = entry.Open();
            using var reader = XmlReader.Create(stream, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit });
            string? current = null;
            var isParagraphStyle = false;
            while (reader.Read())
            {
                if (reader.NodeType != XmlNodeType.Element || reader.NamespaceURI != W)
                {
                    continue;
                }

                switch (reader.LocalName)
                {
                    case "style":
                        current = reader.GetAttribute("styleId", W);
                        isParagraphStyle = reader.GetAttribute("type", W) == "paragraph";
                        break;
                    case "name" when current is not null && isParagraphStyle:
                    {
                        var n = reader.GetAttribute("val", W) ?? string.Empty;
                        if (n.StartsWith("heading ", StringComparison.OrdinalIgnoreCase) && int.TryParse(n[8..], out var h) && h is >= 1 and <= 9)
                        {
                            direct.TryAdd(current, h - 1);
                        }

                        break;
                    }

                    case "basedOn" when current is not null:
                        basedOn[current] = reader.GetAttribute("val", W) ?? string.Empty;
                        break;
                    case "outlineLvl" when current is not null && isParagraphStyle:
                        if (int.TryParse(reader.GetAttribute("val", W), out var lvl))
                        {
                            direct[current] = lvl;
                        }

                        break;
                }
            }
        }

        var resolved = new Dictionary<string, int>(StringComparer.Ordinal);
        foreach (var id in basedOn.Keys.Concat(direct.Keys).Distinct())
        {
            var cursor = id;
            for (var guard = 0; guard < 20 && cursor is not null; guard++)
            {
                if (direct.TryGetValue(cursor, out var lvl))
                {
                    resolved[id] = lvl;
                    break;
                }

                cursor = basedOn.TryGetValue(cursor, out var parent) ? parent : null;
            }
        }

        // Built-in heading ids work even when styles.xml does not define them.
        for (var h = 1; h <= 9; h++)
        {
            resolved.TryAdd($"Heading{h}", h - 1);
        }

        return resolved;
    }

    private static Dictionary<string, string> ReadDocumentChartTargets(ZipArchive zip)
    {
        var map = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var (id, type, target, _) in ReadRelationships(zip, "word/_rels/document.xml.rels"))
        {
            if (type.EndsWith("/chart", StringComparison.Ordinal))
            {
                map[id] = "word/" + target.TrimStart('/').Replace("word/", string.Empty, StringComparison.Ordinal);
            }
        }

        return map;
    }

    private static (string? Title, bool Linked) ReadChart(ZipArchive zip, string chartPath)
    {
        string? title = null;
        try
        {
            var entry = zip.GetEntry(chartPath);
            if (entry is not null)
            {
                using var stream = entry.Open();
                using var reader = XmlReader.Create(stream, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit });
                var inTitle = false;
                var inText = false;
                var sb = new StringBuilder();
                while (reader.Read())
                {
                    if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "title" && reader.NamespaceURI == C)
                    {
                        inTitle = true;
                    }
                    else if (reader.NodeType == XmlNodeType.EndElement && reader.LocalName == "title" && reader.NamespaceURI == C)
                    {
                        break;
                    }
                    else if (inTitle && reader.NodeType == XmlNodeType.Element && reader.LocalName is "t" or "v")
                    {
                        inText = !reader.IsEmptyElement;
                    }
                    else if (reader.NodeType == XmlNodeType.EndElement && reader.LocalName is "t" or "v")
                    {
                        inText = false;
                    }
                    else if (inText && reader.NodeType is XmlNodeType.Text or XmlNodeType.SignificantWhitespace or XmlNodeType.Whitespace)
                    {
                        sb.Append(reader.Value);
                    }
                }

                title = sb.Length > 0 ? sb.ToString().Trim() : null;
            }
        }
        catch
        {
        }

        var dir = Path.GetDirectoryName(chartPath)!.Replace('\\', '/');
        var rels = $"{dir}/_rels/{Path.GetFileName(chartPath)}.rels";
        var linked = ReadRelationships(zip, rels).Any(r => r.External && r.Type.EndsWith("/oleObject", StringComparison.Ordinal));
        return (title, linked);
    }

    private static List<(string Id, string Type, string Target, bool External)> ReadRelationships(ZipArchive zip, string path)
    {
        var list = new List<(string, string, string, bool)>();
        var entry = zip.GetEntry(path);
        if (entry is null)
        {
            return list;
        }

        using var stream = entry.Open();
        using var reader = XmlReader.Create(stream, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit });
        while (reader.Read())
        {
            if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "Relationship")
            {
                list.Add((
                    reader.GetAttribute("Id") ?? string.Empty,
                    reader.GetAttribute("Type") ?? string.Empty,
                    reader.GetAttribute("Target") ?? string.Empty,
                    string.Equals(reader.GetAttribute("TargetMode"), "External", StringComparison.OrdinalIgnoreCase)));
            }
        }

        return list;
    }

    private void ReadAppProperties(ZipArchive zip)
    {
        var entry = zip.GetEntry("docProps/app.xml");
        if (entry is null)
        {
            return;
        }

        try
        {
            using var stream = entry.Open();
            using var reader = XmlReader.Create(stream, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit });
            while (reader.Read())
            {
                if (reader.NodeType != XmlNodeType.Element || reader.IsEmptyElement)
                {
                    continue;
                }

                if (reader.LocalName == "Pages" && int.TryParse(reader.ReadElementContentAsString(), out var pages) && pages > 0)
                {
                    PageCount = pages;
                }
                else if (reader.LocalName == "Words" && int.TryParse(reader.ReadElementContentAsString(), out var words) && words > 0)
                {
                    WordCount = words;
                }
            }
        }
        catch
        {
        }
    }

    private static int CountElements(ZipArchive zip, string path, string localName)
    {
        var entry = zip.GetEntry(path);
        if (entry is null)
        {
            return 0;
        }

        var count = 0;
        using var stream = entry.Open();
        using var reader = XmlReader.Create(stream, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit });
        while (reader.Read())
        {
            if (reader.NodeType == XmlNodeType.Element && reader.LocalName == localName && reader.NamespaceURI == W && reader.Depth == 1)
            {
                count++;
            }
        }

        return count;
    }

    private static int? ReadIntAttribute(XmlReader reader, string localName) =>
        int.TryParse(reader.GetAttribute(localName, W), out var v) ? v : null;
}
