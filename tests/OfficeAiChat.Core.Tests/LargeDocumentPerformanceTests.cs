using System.IO.Compression;
using System.Text;
using OfficeAiChat.Adapters.Scripting;
using OfficeAiChat.Core.Documents;
using OfficeAiChat.Core.Performance;
using Xunit;

namespace OfficeAiChat.Core.Tests;

/// <summary>
/// The infrastructure of DOC/large-document-performance-process.md that runs without Office: the time budget, the
/// [perf] log line, the .docx structure reader (phase 3) and the table-XML reader behind wd.ReadTable.
/// </summary>
public sealed class LargeDocumentPerformanceTests
{
    [Fact]
    public void TimeBudget_ExpiresAndRemembersThatWorkWasCut()
    {
        var budget = TimeBudget.Start(30);
        Assert.False(budget.Expired);
        Assert.False(budget.WasHit);
        Thread.Sleep(60);
        Assert.True(budget.Expired);
        Assert.True(budget.WasHit);
        Assert.Equal(0, budget.RemainingMs);
    }

    [Fact]
    public void TimeBudget_SliceNeverOutlivesItsParent()
    {
        var parent = TimeBudget.Start(40);
        var slice = parent.Slice(5000);
        Assert.True(slice.Milliseconds <= 40);
        Thread.Sleep(60);
        Assert.True(slice.Expired);
    }

    [Fact]
    public void PerfLog_WritesCountsOnly_AndWarnsOverBudget()
    {
        var lines = new List<string>();
        var previous = PerfLog.Sink;
        PerfLog.Sink = lines.Add;
        try
        {
            PerfLog.Record("GetDocumentContext", "Word", 2500, 1500, budgetHit: true, new Dictionary<string, long> { ["paras"] = 2130 });
            PerfLog.Record("ListVisuals", "Word", 120, 1000);
        }
        finally
        {
            PerfLog.Sink = previous;
        }

        Assert.Equal("[perf] WARN op=GetDocumentContext app=Word ms=2500 budgetMs=1500 budgetHit=true paras=2130", lines[0]);
        Assert.StartsWith("[perf] op=ListVisuals app=Word ms=120", lines[1]);
    }

    [Fact]
    public void WordPackageIndex_ReadsStructureLikeWordCountsIt()
    {
        var index = WordPackageIndex.Read(new MemoryStream(BuildDocx()));

        // 5 body paragraphs + table (2 rows × 2 cell paragraphs + 2 end-of-row marks) + the chart's paragraph
        Assert.Equal(12, index.ParagraphCount);
        Assert.Equal(1, index.TableCount);
        Assert.Collection(index.Headings,
            h => { Assert.Equal(1, h.Level); Assert.Equal("Chương 1", h.Text); Assert.Equal(1, h.ParagraphNumber); },
            h => { Assert.Equal(2, h.Level); Assert.Equal("Mục con theo style kế thừa", h.Text); },
            h => { Assert.Equal(3, h.Level); Assert.Equal("Cấp 3 đặt trực tiếp", h.Text); });
        Assert.Equal("Đoạn thường có  tab", index.LeadingParagraphs[0].Text);
        Assert.Equal("Còn lại", index.LeadingParagraphs[1].Text); // text inside w:del is not counted as text

        var table = Assert.Single(index.Tables);
        Assert.Equal(2, table.Rows);
        Assert.Equal(3, table.Columns); // gridSpan 2 + 1
        Assert.True(table.HasMergedCells);
        Assert.Equal(["Gộp", "C"], table.SampleRows[0]);

        var chart = Assert.Single(index.Charts);
        Assert.Equal("Khối lượng", chart.Title);
        Assert.True(chart.LinkedToExternalFile);
        Assert.Equal(1, index.PictureCount);
        Assert.Equal(2, index.RevisionCount);
        Assert.Equal(1, index.CommentCount);
        Assert.Equal(47, index.PageCount);
    }

    [Fact]
    public void WordPackageIndex_CachesUntilTheFileChanges()
    {
        var path = Path.Combine(Path.GetTempPath(), $"officeai-index-{Guid.NewGuid():N}.docx");
        File.WriteAllBytes(path, BuildDocx());
        try
        {
            var first = WordPackageIndex.TryGet(path);
            Assert.NotNull(first);
            Assert.Same(first, WordPackageIndex.TryGet(path));

            File.WriteAllBytes(path, BuildDocx(extraParagraphs: 3));
            File.SetLastWriteTimeUtc(path, DateTime.UtcNow.AddMinutes(1));
            var second = WordPackageIndex.TryGet(path);
            Assert.NotSame(first, second);
            Assert.Equal(first!.ParagraphCount + 3, second!.ParagraphCount);

            // Word keeps the document open while we read it.
            using var held = new FileStream(path, FileMode.Open, FileAccess.ReadWrite, FileShare.Read);
            File.SetLastWriteTimeUtc(path, DateTime.UtcNow.AddMinutes(2));
            Assert.NotNull(WordPackageIndex.TryGet(path));
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Fact]
    public void WordPackageIndex_ReturnsNullForAFileThatIsNotADocx()
    {
        var path = Path.Combine(Path.GetTempPath(), $"officeai-index-{Guid.NewGuid():N}.docx");
        File.WriteAllText(path, "not a zip");
        try
        {
            Assert.Null(WordPackageIndex.TryGet(path));
            Assert.Null(WordPackageIndex.TryGet(path + ".missing"));
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Fact]
    public void WordTableXml_PlacesMergedCellsOnTheirGridColumns()
    {
        const string w = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";
        var xml = $"<pkg:package xmlns:pkg=\"http://schemas.microsoft.com/office/2006/xmlPackage\"><pkg:part><pkg:xmlData><w:document {w}><w:body><w:tbl>" +
                  "<w:tr><w:tc><w:tcPr><w:gridSpan w:val=\"2\"/></w:tcPr><w:p><w:r><w:t>AB</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>C</w:t></w:r></w:p></w:tc></w:tr>" +
                  "<w:tr><w:tc><w:tcPr><w:vMerge w:val=\"restart\"/></w:tcPr><w:p><w:r><w:t>Dọc</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>x</w:t></w:r></w:p><w:p><w:r><w:t>y</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>z</w:t></w:r></w:p></w:tc></w:tr>" +
                  "<w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc><w:tc><w:p><w:r><w:t>lồng</w:t></w:r></w:p>" +
                  "<w:tbl><w:tr><w:tc><w:p><w:r><w:t>trong</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/></w:tc><w:tc><w:p><w:r><w:t>q</w:t></w:r></w:p></w:tc></w:tr>" +
                  "<w:tr><w:trPr><w:gridBefore w:val=\"1\"/></w:trPr><w:tc><w:p><w:r><w:t>b2</w:t></w:r></w:p></w:tc></w:tr>" +
                  "</w:tbl><w:tbl><w:tr><w:tc><w:p><w:r><w:t>bảng khác</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:body></w:document></pkg:xmlData></pkg:part></pkg:package>";
        var grid = Empty(4, 3);
        Assert.True(WordTableXml.TryFill(xml, grid));
        Assert.Equal(["AB", "", "C"], Row(grid, 0));
        Assert.Equal(["Dọc", "x\ny", "z"], Row(grid, 1));
        Assert.Equal(["", "lồng\ntrong", "q"], Row(grid, 2));
        Assert.Equal(["", "b2", ""], Row(grid, 3));

        var small = Empty(1, 1);
        Assert.True(WordTableXml.TryFill(xml, small)); // fewer rows/columns asked than the table has
        Assert.Equal("AB", small[0, 0]);
        Assert.False(WordTableXml.TryFill("<x/>", Empty(1, 1)));
        Assert.False(WordTableXml.TryFill(null, Empty(1, 1)));
    }

    private static string[,] Empty(int rows, int cols)
    {
        var g = new string[rows, cols];
        for (var r = 0; r < rows; r++)
            for (var c = 0; c < cols; c++)
                g[r, c] = string.Empty;
        return g;
    }

    private static string[] Row(string[,] g, int r) => Enumerable.Range(0, g.GetLength(1)).Select(c => g[r, c]).ToArray();

    private static byte[] BuildDocx(int extraParagraphs = 0)
    {
        const string ns = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" " +
                          "xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" " +
                          "xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"";
        var body = new StringBuilder()
            .Append("<w:p><w:pPr><w:pStyle w:val=\"Heading1\"/></w:pPr><w:r><w:t>Chương 1</w:t></w:r></w:p>")
            .Append("<w:p><w:r><w:t xml:space=\"preserve\">Đoạn thường có </w:t></w:r><w:r><w:tab/><w:t>tab</w:t></w:r><w:r><w:drawing><wp:inline><a:graphic><a:graphicData uri=\"pic\"/></a:graphic></wp:inline></w:drawing></w:r></w:p>")
            .Append("<w:p><w:pPr><w:pStyle w:val=\"SubHead\"/></w:pPr><w:r><w:t>Mục con theo style kế thừa</w:t></w:r></w:p>")
            .Append("<w:p><w:del w:id=\"1\" w:author=\"a\"><w:r><w:delText>đã xóa</w:delText></w:r></w:del><w:ins w:id=\"2\" w:author=\"a\"><w:r><w:t>Còn lại</w:t></w:r></w:ins></w:p>")
            .Append("<w:p><w:pPr><w:outlineLvl w:val=\"2\"/></w:pPr><w:r><w:t>Cấp 3 đặt trực tiếp</w:t></w:r><w:commentReference w:id=\"0\"/></w:p>")
            .Append("<w:tbl><w:tblGrid><w:gridCol/><w:gridCol/><w:gridCol/></w:tblGrid>")
            .Append("<w:tr><w:tc><w:tcPr><w:gridSpan w:val=\"2\"/></w:tcPr><w:p><w:r><w:t>Gộp</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>C</w:t></w:r></w:p></w:tc></w:tr>")
            .Append("<w:tr><w:tc><w:p><w:r><w:t>1</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>2</w:t></w:r></w:p></w:tc></w:tr></w:tbl>")
            .Append("<w:p><w:r><w:drawing><wp:inline><a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"><c:chart r:id=\"rIdC\"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>");
        for (var i = 0; i < extraParagraphs; i++)
        {
            body.Append("<w:p><w:r><w:t>thêm</w:t></w:r></w:p>");
        }

        using var ms = new MemoryStream();
        using (var zip = new ZipArchive(ms, ZipArchiveMode.Create, leaveOpen: true))
        {
            void Add(string name, string content)
            {
                using var s = new StreamWriter(zip.CreateEntry(name).Open(), new UTF8Encoding(false));
                s.Write(content);
            }

            Add("word/document.xml", $"<w:document {ns}><w:body>{body}<w:sectPr/></w:body></w:document>");
            Add("word/styles.xml",
                "<w:styles xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">" +
                "<w:style w:type=\"paragraph\" w:styleId=\"Heading2\"><w:name w:val=\"heading 2\"/></w:style>" +
                "<w:style w:type=\"paragraph\" w:styleId=\"SubHead\"><w:name w:val=\"Sub head\"/><w:basedOn w:val=\"Heading2\"/></w:style></w:styles>");
            Add("word/_rels/document.xml.rels",
                "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rIdC\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart\" Target=\"charts/chart1.xml\"/></Relationships>");
            Add("word/charts/chart1.xml",
                "<c:chartSpace xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><c:chart><c:title><c:tx><c:rich><a:p><a:r><a:t>Khối lượng</a:t></a:r></a:p></c:rich></c:tx></c:title></c:chart></c:chartSpace>");
            Add("word/charts/_rels/chart1.xml.rels",
                "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rIdD\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject\" Target=\"file:///C:/x.xlsx\" TargetMode=\"External\"/></Relationships>");
            Add("word/comments.xml", "<w:comments xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:comment w:id=\"0\"><w:p/></w:comment></w:comments>");
            Add("docProps/app.xml", "<Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/extended-properties\"><Pages>47</Pages><Words>900</Words></Properties>");
        }

        return ms.ToArray();
    }
}
