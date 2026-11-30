using System.Drawing;
using System.Drawing.Imaging;
using System.IO.Compression;
using System.Security;
using System.Text;

namespace OfficeAiChat.RealOfficeTests;

/// <summary>
/// --make-corpus[=dir]: writes the Word performance corpus of DOC/large-document-performance-process.md (section 3)
/// as plain OpenXML packages — deterministic (fixed seed), no Office and no clipboard needed. Default folder:
/// artifacts\perf-corpus. Real documents are listed (one path per line) in real-files.txt in that folder.
/// </summary>
internal static class CorpusBuilder
{
    private sealed record Spec(
        string Name,
        int Paragraphs,
        int HeadingEvery,
        int Tables,
        int TableRows,
        int TableCols,
        int Images,
        bool MixedHighlights = false,
        int Revisions = 0,
        int Comments = 0,
        int Charts = 0,
        bool ChartsMissingSource = false);

    private static readonly Spec[] Specs =
    [
        new("W-S", 120, 15, 2, 6, 4, 3),
        new("W-M", 1500, 50, 30, 12, 6, 60),
        new("W-L", 15000, 600, 200, 10, 6, 300),
        new("W-HL", 1500, 50, 30, 12, 6, 20, MixedHighlights: true),
        new("W-TRACK", 600, 40, 5, 6, 4, 5, Revisions: 500, Comments: 100),
        new("W-CHART", 120, 15, 2, 6, 4, 2, Charts: 4),
        new("W-CHART-MISSING", 120, 15, 2, 6, 4, 2, Charts: 4, ChartsMissingSource: true),
    ];

    public static string DefaultDirectory(string addInDir)
    {
        var dir = new DirectoryInfo(addInDir);
        while (dir is not null && !Directory.Exists(Path.Combine(dir.FullName, "artifacts")))
        {
            dir = dir.Parent;
        }

        return Path.Combine(dir?.FullName ?? Directory.GetCurrentDirectory(), "artifacts", "perf-corpus");
    }

    public static void Build(string outDir)
    {
        Directory.CreateDirectory(outDir);
        var image = MakePng();
        var workbook = MakeXlsx();
        foreach (var spec in Specs)
        {
            var path = Path.Combine(outDir, spec.Name + ".docx");
            string? chartSource = null;
            if (spec.Charts > 0)
            {
                chartSource = Path.Combine(outDir, spec.Name + "-data.xlsx");
                if (spec.ChartsMissingSource)
                {
                    File.Delete(chartSource); // the link points at a workbook that is gone (moved report folder)
                }
                else
                {
                    File.WriteAllBytes(chartSource, workbook);
                }
            }

            WriteDocx(path, spec, image, chartSource);
            Console.WriteLine($"  {spec.Name}.docx  {new FileInfo(path).Length / 1024} KB");
        }

        try
        {
            OfficeCorpusBuilder.Build(outDir);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"  Excel/PowerPoint corpus: {(ex.InnerException ?? ex).Message}");
        }

        var realList = Path.Combine(outDir, "real-files.txt");
        if (!File.Exists(realList))
        {
            File.WriteAllText(realList, "# Đường dẫn file thật (mỗi dòng 1 file), không commit.\r\n");
        }
    }

    /// <summary>Corpus files plus the real files listed in real-files.txt.</summary>
    public static List<string> ListDocuments(string dirOrFile)
    {
        if (File.Exists(dirOrFile))
        {
            return [dirOrFile];
        }

        var files = Specs.Select(s => Path.Combine(dirOrFile, s.Name + ".docx"))
            .Concat(new[] { "X-S", "X-L", "X-MANY", "X-LINK" }.Select(n => Path.Combine(dirOrFile, n + ".xlsx")))
            .Concat(new[] { "P-S", "P-L", "P-CHART", "P-CHART-MISSING" }.Select(n => Path.Combine(dirOrFile, n + ".pptx")))
            .Where(File.Exists)
            .ToList();
        var realList = Path.Combine(dirOrFile, "real-files.txt");
        if (File.Exists(realList))
        {
            files.AddRange(File.ReadAllLines(realList)
                .Select(l => l.Trim())
                .Where(l => l.Length > 0 && !l.StartsWith('#') && File.Exists(l)));
        }

        return files;
    }

    // ---------------------------------------------------------------- content

    private static readonly string[] Words =
    [
        "báo", "cáo", "tiến", "độ", "thi", "công", "kết", "cấu", "thép", "bê", "tông", "khối", "lượng", "hạng", "mục",
        "nghiệm", "thu", "vật", "tư", "nhà", "thầu", "giám", "sát", "kế", "hoạch", "tháng", "tuần", "chi", "phí",
        "an", "toàn", "lao", "động", "hồ", "sơ", "bản", "vẽ", "điều", "chỉnh", "phát", "sinh", "dự", "án", "công", "trình",
    ];

    private static string Sentence(Random rnd, int min = 8, int max = 30)
    {
        var n = rnd.Next(min, max);
        var sb = new StringBuilder();
        for (var i = 0; i < n; i++)
        {
            if (i > 0) sb.Append(' ');
            sb.Append(Words[rnd.Next(Words.Length)]);
        }

        sb[0] = char.ToUpperInvariant(sb[0]);
        return sb.Append('.').ToString();
    }

    private static string Esc(string s) => SecurityElement.Escape(s) ?? string.Empty;

    private static string Run(string text, string? highlight = null) =>
        highlight is null
            ? $"<w:r><w:t xml:space=\"preserve\">{Esc(text)}</w:t></w:r>"
            : $"<w:r><w:rPr><w:highlight w:val=\"{highlight}\"/></w:rPr><w:t xml:space=\"preserve\">{Esc(text)}</w:t></w:r>";

    private static readonly string[] HighlightColors = ["yellow", "green", "cyan", "magenta", "lightGray"];

    private static void WriteDocx(string path, Spec spec, byte[] png, string? chartSource)
    {
        var rnd = new Random(20261130 + spec.Name.Sum(ch => ch)); // stable seed (string.GetHashCode is per-process)
        var body = new StringBuilder();
        var docPrId = 1;
        var revisionId = 1;
        var commentId = 0;
        var comments = new StringBuilder();
        var tableEvery = spec.Tables > 0 ? Math.Max(1, spec.Paragraphs / (spec.Tables + 1)) : int.MaxValue;
        var imageEvery = spec.Images > 0 ? Math.Max(1, spec.Paragraphs / (spec.Images + 1)) : int.MaxValue;
        var chartEvery = spec.Charts > 0 ? Math.Max(1, spec.Paragraphs / (spec.Charts + 1)) : int.MaxValue;
        var revisionEvery = spec.Revisions > 0 ? Math.Max(1, spec.Paragraphs / spec.Revisions) : int.MaxValue;
        var commentEvery = spec.Comments > 0 ? Math.Max(1, spec.Paragraphs / spec.Comments) : int.MaxValue;
        int tables = 0, images = 0, charts = 0, revisions = 0, heading = 0;

        for (var i = 1; i <= spec.Paragraphs; i++)
        {
            if (i % spec.HeadingEvery == 1 || spec.HeadingEvery == 1)
            {
                heading++;
                var level = heading % 5 == 1 ? 1 : 2;
                body.Append($"<w:p><w:pPr><w:pStyle w:val=\"Heading{level}\"/></w:pPr>{Run($"{heading}. {Sentence(rnd, 3, 7)}")}</w:p>");
                continue;
            }

            var bullet = rnd.Next(10) == 0;
            var pPr = bullet ? "<w:pPr><w:pStyle w:val=\"ListParagraph\"/><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr></w:pPr>" : string.Empty;
            var p = new StringBuilder("<w:p>").Append(pPr);
            var text = Sentence(rnd);

            if (spec.MixedHighlights && rnd.Next(3) == 0)
            {
                // part plain, part highlighted in one or two colours: a "mixed" paragraph
                var cut = text.Length / 3;
                p.Append(Run(text[..cut])).Append(Run(text[cut..(2 * cut)], HighlightColors[rnd.Next(HighlightColors.Length)]));
                p.Append(rnd.Next(2) == 0 ? Run(text[(2 * cut)..]) : Run(text[(2 * cut)..], HighlightColors[rnd.Next(HighlightColors.Length)]));
            }
            else if (revisions < spec.Revisions && i % revisionEvery == 0)
            {
                revisions++;
                p.Append(Run(text));
                p.Append(revisions % 2 == 0
                    ? $"<w:ins w:id=\"{revisionId++}\" w:author=\"Kiểm thử\" w:date=\"2026-11-01T08:00:00Z\">{Run(" " + Sentence(rnd, 3, 8))}</w:ins>"
                    : $"<w:del w:id=\"{revisionId++}\" w:author=\"Kiểm thử\" w:date=\"2026-11-01T08:00:00Z\"><w:r><w:delText xml:space=\"preserve\"> {Esc(Sentence(rnd, 3, 8))}</w:delText></w:r></w:del>");
            }
            else if (commentId < spec.Comments && i % commentEvery == 0)
            {
                var id = commentId++;
                p.Append($"<w:commentRangeStart w:id=\"{id}\"/>").Append(Run(text)).Append($"<w:commentRangeEnd w:id=\"{id}\"/><w:r><w:commentReference w:id=\"{id}\"/></w:r>");
                comments.Append($"<w:comment w:id=\"{id}\" w:author=\"Kiểm thử\" w:date=\"2026-11-01T08:00:00Z\" w:initials=\"KT\"><w:p>{Run(Sentence(rnd, 4, 12))}</w:p></w:comment>");
            }
            else
            {
                p.Append(Run(text));
            }

            body.Append(p).Append("</w:p>");

            if (tables < spec.Tables && i % tableEvery == 0)
            {
                tables++;
                body.Append(Table(rnd, spec.TableRows, spec.TableCols, spec.MixedHighlights));
            }

            if (images < spec.Images && i % imageEvery == 0)
            {
                images++;
                var id = docPrId++;
                body.Append($"<w:p><w:r><w:drawing><wp:inline distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\"><wp:extent cx=\"3048000\" cy=\"2286000\"/><wp:docPr id=\"{id}\" name=\"Hình {id}\"/>" +
                    "<a:graphic xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/picture\">" +
                    $"<pic:pic xmlns:pic=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"><pic:nvPicPr><pic:cNvPr id=\"{id}\" name=\"anh{id}.png\"/><pic:cNvPicPr/></pic:nvPicPr>" +
                    "<pic:blipFill><a:blip r:embed=\"rIdImg\"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>" +
                    "<pic:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"3048000\" cy=\"2286000\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>" +
                    "</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>");
            }

            if (charts < spec.Charts && i % chartEvery == 0)
            {
                charts++;
                var id = docPrId++;
                body.Append($"<w:p><w:r><w:drawing><wp:inline distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\"><wp:extent cx=\"5486400\" cy=\"3200400\"/><wp:docPr id=\"{id}\" name=\"Biểu đồ {charts}\"/>" +
                    "<a:graphic xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/chart\">" +
                    $"<c:chart xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" r:id=\"rIdChart{charts}\"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>");
            }
        }

        body.Append("<w:sectPr><w:pgSz w:w=\"11906\" w:h=\"16838\"/><w:pgMar w:top=\"1134\" w:right=\"1134\" w:bottom=\"1134\" w:left=\"1701\" w:header=\"709\" w:footer=\"709\" w:gutter=\"0\"/></w:sectPr>");

        const string ns = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" " +
                          "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" " +
                          "xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\"";

        File.Delete(path);
        using var zip = ZipFile.Open(path, ZipArchiveMode.Create);
        var types = new StringBuilder(
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" +
            "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>" +
            "<Default Extension=\"xml\" ContentType=\"application/xml\"/><Default Extension=\"png\" ContentType=\"image/png\"/>" +
            "<Default Extension=\"xlsx\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet\"/>" +
            "<Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/>" +
            "<Override PartName=\"/word/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml\"/>" +
            "<Override PartName=\"/word/numbering.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml\"/>" +
            "<Override PartName=\"/docProps/app.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.extended-properties+xml\"/>");
        var rels = new StringBuilder(
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
            "<Relationship Id=\"rIdStyles\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>" +
            "<Relationship Id=\"rIdNum\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering\" Target=\"numbering.xml\"/>" +
            "<Relationship Id=\"rIdImg\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"media/image1.png\"/>");

        if (commentId > 0)
        {
            types.Append("<Override PartName=\"/word/comments.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml\"/>");
            rels.Append("<Relationship Id=\"rIdComments\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments\" Target=\"comments.xml\"/>");
            Add(zip, "word/comments.xml", $"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><w:comments {ns}>{comments}</w:comments>");
        }

        for (var c = 1; c <= charts; c++)
        {
            types.Append($"<Override PartName=\"/word/charts/chart{c}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.drawingml.chart+xml\"/>");
            rels.Append($"<Relationship Id=\"rIdChart{c}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart\" Target=\"charts/chart{c}.xml\"/>");
            Add(zip, $"word/charts/chart{c}.xml", ChartXml(rnd, c));
            var target = new Uri(chartSource!).AbsoluteUri;
            Add(zip, $"word/charts/_rels/chart{c}.xml.rels",
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                $"<Relationship Id=\"rIdData\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject\" Target=\"{Esc(target)}\" TargetMode=\"External\"/></Relationships>");
        }

        types.Append("</Types>");
        rels.Append("</Relationships>");
        Add(zip, "[Content_Types].xml", types.ToString());
        Add(zip, "_rels/.rels",
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
            "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/>" +
            "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties\" Target=\"docProps/app.xml\"/></Relationships>");
        Add(zip, "docProps/app.xml",
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/extended-properties\"><Application>OfficeAi corpus</Application></Properties>");
        Add(zip, "word/_rels/document.xml.rels", rels.ToString());
        Add(zip, "word/document.xml", $"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><w:document {ns}><w:body>{body}</w:body></w:document>");
        Add(zip, "word/styles.xml", StylesXml);
        Add(zip, "word/numbering.xml", NumberingXml);
        var media = zip.CreateEntry("word/media/image1.png", CompressionLevel.NoCompression);
        using (var s = media.Open())
        {
            s.Write(png);
        }
    }

    private static string Table(Random rnd, int rows, int cols, bool highlights)
    {
        var w = 9000 / cols;
        var sb = new StringBuilder("<w:tbl><w:tblPr><w:tblStyle w:val=\"TableGrid\"/><w:tblW w:w=\"5000\" w:type=\"pct\"/></w:tblPr><w:tblGrid>");
        for (var c = 0; c < cols; c++) sb.Append($"<w:gridCol w:w=\"{w}\"/>");
        sb.Append("</w:tblGrid>");
        for (var r = 0; r < rows; r++)
        {
            sb.Append("<w:tr>");
            for (var c = 0; c < cols; c++)
            {
                if (r == 0 && c == 1)
                {
                    continue; // covered by the header's gridSpan
                }

                var tcPr = new StringBuilder($"<w:tcPr><w:tcW w:w=\"{w}\" w:type=\"dxa\"/>");
                if (r == 0 && c == 0) tcPr.Append("<w:gridSpan w:val=\"2\"/>");
                if (c == 0 && r == 1) tcPr.Append("<w:vMerge w:val=\"restart\"/>");
                if (c == 0 && r == 2) tcPr.Append("<w:vMerge/>");
                tcPr.Append("</w:tcPr>");
                var text = r == 0 ? $"Cột {c + 1}" : (c == 0 ? $"Mục {r}" : rnd.Next(1, 99999).ToString("N0", System.Globalization.CultureInfo.InvariantCulture));
                var hl = highlights && r > 0 && rnd.Next(6) == 0 ? HighlightColors[rnd.Next(HighlightColors.Length)] : null;
                sb.Append($"<w:tc>{tcPr}<w:p>{(c == 0 && r == 2 ? string.Empty : Run(text, hl))}</w:p></w:tc>");
            }

            sb.Append("</w:tr>");
        }

        return sb.Append("</w:tbl>").ToString();
    }

    internal static byte[] MakePngForCorpus() => MakePng();

    internal static byte[] MakeXlsxForCorpus() => MakeXlsx();

    internal static string ChartXmlForCorpus(Random rnd, int index) => ChartXml(rnd, index);

    private static string ChartXml(Random rnd, int index)
    {
        var cats = new StringBuilder();
        var vals = new StringBuilder();
        for (var i = 0; i < 6; i++)
        {
            cats.Append($"<c:pt idx=\"{i}\"><c:v>Tháng {i + 6}</c:v></c:pt>");
            vals.Append($"<c:pt idx=\"{i}\"><c:v>{rnd.Next(100, 900)}</c:v></c:pt>");
        }

        return "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
               "<c:chartSpace xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">" +
               $"<c:chart><c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>Khối lượng {index}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val=\"0\"/></c:title><c:autoTitleDeleted val=\"0\"/>" +
               "<c:plotArea><c:layout/><c:barChart><c:barDir val=\"col\"/><c:grouping val=\"clustered\"/><c:varyColors val=\"0\"/>" +
               "<c:ser><c:idx val=\"0\"/><c:order val=\"0\"/><c:tx><c:strRef><c:f>Sheet1!$B$1</c:f><c:strCache><c:ptCount val=\"1\"/><c:pt idx=\"0\"><c:v>Tấn</c:v></c:pt></c:strCache></c:strRef></c:tx>" +
               $"<c:cat><c:strRef><c:f>Sheet1!$A$2:$A$7</c:f><c:strCache><c:ptCount val=\"6\"/>{cats}</c:strCache></c:strRef></c:cat>" +
               $"<c:val><c:numRef><c:f>Sheet1!$B$2:$B$7</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val=\"6\"/>{vals}</c:numCache></c:numRef></c:val></c:ser>" +
               "<c:axId val=\"111\"/><c:axId val=\"222\"/></c:barChart>" +
               "<c:catAx><c:axId val=\"111\"/><c:scaling><c:orientation val=\"minMax\"/></c:scaling><c:delete val=\"0\"/><c:axPos val=\"b\"/><c:crossAx val=\"222\"/></c:catAx>" +
               "<c:valAx><c:axId val=\"222\"/><c:scaling><c:orientation val=\"minMax\"/></c:scaling><c:delete val=\"0\"/><c:axPos val=\"l\"/><c:crossAx val=\"111\"/></c:valAx></c:plotArea>" +
               "<c:plotVisOnly val=\"1\"/></c:chart><c:externalData r:id=\"rIdData\"><c:autoUpdate val=\"0\"/></c:externalData></c:chartSpace>";
    }

    private const string StylesXml =
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><w:styles xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">" +
        "<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii=\"Times New Roman\" w:hAnsi=\"Times New Roman\" w:cs=\"Times New Roman\"/><w:sz w:val=\"26\"/></w:rPr></w:rPrDefault>" +
        "<w:pPrDefault><w:pPr><w:spacing w:after=\"120\"/></w:pPr></w:pPrDefault></w:docDefaults>" +
        "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style>" +
        "<w:style w:type=\"paragraph\" w:styleId=\"Heading1\"><w:name w:val=\"heading 1\"/><w:basedOn w:val=\"Normal\"/><w:next w:val=\"Normal\"/><w:pPr><w:keepNext/><w:spacing w:before=\"240\"/><w:outlineLvl w:val=\"0\"/></w:pPr><w:rPr><w:b/><w:sz w:val=\"32\"/></w:rPr></w:style>" +
        "<w:style w:type=\"paragraph\" w:styleId=\"Heading2\"><w:name w:val=\"heading 2\"/><w:basedOn w:val=\"Normal\"/><w:next w:val=\"Normal\"/><w:pPr><w:keepNext/><w:spacing w:before=\"200\"/><w:outlineLvl w:val=\"1\"/></w:pPr><w:rPr><w:b/><w:sz w:val=\"28\"/></w:rPr></w:style>" +
        "<w:style w:type=\"paragraph\" w:styleId=\"ListParagraph\"><w:name w:val=\"List Paragraph\"/><w:basedOn w:val=\"Normal\"/><w:pPr><w:ind w:left=\"720\"/></w:pPr></w:style>" +
        "<w:style w:type=\"table\" w:styleId=\"TableGrid\"><w:name w:val=\"Table Grid\"/><w:tblPr><w:tblBorders>" +
        "<w:top w:val=\"single\" w:sz=\"4\" w:space=\"0\" w:color=\"auto\"/><w:left w:val=\"single\" w:sz=\"4\" w:space=\"0\" w:color=\"auto\"/><w:bottom w:val=\"single\" w:sz=\"4\" w:space=\"0\" w:color=\"auto\"/>" +
        "<w:right w:val=\"single\" w:sz=\"4\" w:space=\"0\" w:color=\"auto\"/><w:insideH w:val=\"single\" w:sz=\"4\" w:space=\"0\" w:color=\"auto\"/><w:insideV w:val=\"single\" w:sz=\"4\" w:space=\"0\" w:color=\"auto\"/>" +
        "</w:tblBorders></w:tblPr></w:style></w:styles>";

    private const string NumberingXml =
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><w:numbering xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">" +
        "<w:abstractNum w:abstractNumId=\"0\"><w:multiLevelType w:val=\"hybridMultilevel\"/><w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/><w:numFmt w:val=\"bullet\"/><w:lvlText w:val=\"•\"/><w:lvlJc w:val=\"left\"/><w:pPr><w:ind w:left=\"720\" w:hanging=\"360\"/></w:pPr></w:lvl></w:abstractNum>" +
        "<w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/></w:num></w:numbering>";

    private static void Add(ZipArchive zip, string name, string content)
    {
        var entry = zip.CreateEntry(name, CompressionLevel.Optimal);
        using var w = new StreamWriter(entry.Open(), new UTF8Encoding(false));
        w.Write(content);
    }

    /// <summary>A photo-like 1024x768 PNG (noise + gradient, compresses poorly like real photos).</summary>
    private static byte[] MakePng()
    {
        using var bmp = new Bitmap(1024, 768, PixelFormat.Format24bppRgb);
        var rnd = new Random(7);
        var data = bmp.LockBits(new Rectangle(0, 0, bmp.Width, bmp.Height), ImageLockMode.WriteOnly, bmp.PixelFormat);
        var bytes = new byte[data.Stride * bmp.Height];
        for (var y = 0; y < bmp.Height; y++)
        {
            for (var x = 0; x < bmp.Width; x++)
            {
                var o = y * data.Stride + x * 3;
                bytes[o] = (byte)(x / 4 + rnd.Next(40));
                bytes[o + 1] = (byte)(y / 3 + rnd.Next(40));
                bytes[o + 2] = (byte)(128 + rnd.Next(60));
            }
        }

        System.Runtime.InteropServices.Marshal.Copy(bytes, 0, data.Scan0, bytes.Length);
        bmp.UnlockBits(data);
        using var ms = new MemoryStream();
        bmp.Save(ms, ImageFormat.Png);
        return ms.ToArray();
    }

    /// <summary>A minimal workbook with the chart's data (Sheet1!A1:B7), used as the linked chart source.</summary>
    private static byte[] MakeXlsx()
    {
        using var ms = new MemoryStream();
        using (var zip = new ZipArchive(ms, ZipArchiveMode.Create, leaveOpen: true))
        {
            Add(zip, "[Content_Types].xml",
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" +
                "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/>" +
                "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>" +
                "<Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/></Types>");
            Add(zip, "_rels/.rels",
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>");
            Add(zip, "xl/workbook.xml",
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">" +
                "<sheets><sheet name=\"Sheet1\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>");
            Add(zip, "xl/_rels/workbook.xml.rels",
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/></Relationships>");
            var rows = new StringBuilder("<row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><t>Tháng</t></is></c><c r=\"B1\" t=\"inlineStr\"><is><t>Tấn</t></is></c></row>");
            for (var i = 0; i < 6; i++)
            {
                rows.Append($"<row r=\"{i + 2}\"><c r=\"A{i + 2}\" t=\"inlineStr\"><is><t>Tháng {i + 6}</t></is></c><c r=\"B{i + 2}\"><v>{(i + 1) * 100}</v></c></row>");
            }

            Add(zip, "xl/worksheets/sheet1.xml",
                $"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData>{rows}</sheetData></worksheet>");
        }

        return ms.ToArray();
    }
}
