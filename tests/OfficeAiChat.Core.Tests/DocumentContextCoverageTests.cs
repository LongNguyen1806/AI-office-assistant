using System.Collections;
using System.Drawing;
using System.Drawing.Imaging;
using System.Dynamic;
using System.Reflection;
using System.Runtime.ExceptionServices;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using OfficeAiChat.Adapters;
using OfficeAiChat.Adapters.Media;
using OfficeAiChat.Adapters.Scripting;
using OfficeAiChat.Core.Abstractions;
using OfficeAiChat.Core.Prompts;
using Xunit;

namespace OfficeAiChat.Core.Tests;

public sealed class DocumentContextCoverageTests
{
    public sealed class OneBasedList<T> : IEnumerable<T>
    {
        private readonly List<T> _items;
        public OneBasedList(IEnumerable<T> items) => _items = items.ToList();
        public int Count => _items.Count;
        [System.Runtime.CompilerServices.IndexerName("ComElement")]
        public T this[int oneBasedIndex] => _items[oneBasedIndex - 1];
        public T Item(int oneBasedIndex) => _items[oneBasedIndex - 1];
        public T? First => _items.Count > 0 ? _items[0] : default;
        public IEnumerator<T> GetEnumerator() => _items.GetEnumerator();
        IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
    }

    private static T RunSta<T>(Func<T> func)
    {
        T result = default!;
        Exception? error = null;
        var thread = new Thread(() =>
        {
            try { result = func(); }
            catch (Exception ex) { error = ex; }
        });
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        thread.Join();
        if (error is not null) ExceptionDispatchInfo.Throw(error);
        return result;
    }

    // ---------------------------------------------------------------- PowerPoint

    [Fact]
    public async Task PowerPoint_GetDocumentContext_ReadsAllSlidesGroupsTablesSmartArtChartsNotesCommentsAndLinks()
    {
        dynamic textBox = new ExpandoObject();
        textBox.Name = "TitleBox";
        textBox.Type = 17;
        textBox.HasTextFrame = -1;
        textBox.TextFrame = new ExpandoObject();
        textBox.TextFrame.HasText = -1;
        textBox.TextFrame.TextRange = new ExpandoObject();
        textBox.TextFrame.TextRange.Text = "Báo cáo Quý 3";

        dynamic groupedChild = new ExpandoObject();
        groupedChild.Name = "GroupChildText";
        groupedChild.Type = 17;
        groupedChild.HasTextFrame = -1;
        groupedChild.TextFrame = new ExpandoObject();
        groupedChild.TextFrame.HasText = -1;
        groupedChild.TextFrame.TextRange = new ExpandoObject();
        groupedChild.TextFrame.TextRange.Text = "Nội dung bên trong Group";

        dynamic groupShape = new ExpandoObject();
        groupShape.Name = "Group 1";
        groupShape.Type = 6; // msoGroup
        groupShape.HasTextFrame = 0;
        groupShape.GroupItems = new OneBasedList<object>([groupedChild]);

        var tableShape = new FakePptTableShape("Bảng Chi Phí", new[,]
        {
            { "Hạng mục", "Ngân sách" },
            { "Máy chủ", "120M" }
        });

        dynamic node1 = new ExpandoObject();
        node1.Level = 1;
        node1.TextFrame2 = new ExpandoObject();
        node1.TextFrame2.TextRange = new ExpandoObject();
        node1.TextFrame2.TextRange.Text = "Bước 1: Thu thập";
        dynamic node2 = new ExpandoObject();
        node2.Level = 2;
        node2.TextFrame2 = new ExpandoObject();
        node2.TextFrame2.TextRange = new ExpandoObject();
        node2.TextFrame2.TextRange.Text = "Kiểm tra số liệu";

        dynamic smartShape = new ExpandoObject();
        smartShape.Name = "QuyTrinh";
        smartShape.Type = 24;
        smartShape.HasTextFrame = 0;
        smartShape.HasTable = 0;
        smartShape.HasSmartArt = -1;
        smartShape.SmartArt = new ExpandoObject();
        smartShape.SmartArt.AllNodes = new OneBasedList<object>([node1, node2]);

        var pptChartShape = new FakeChartShape("Biểu đồ Doanh thu", "Doanh thu theo quý", 51, [
            ("2026", "=SERIES(\"2026\",Sheet1!$A$2:$A$5,Sheet1!$B$2:$B$5,1)")
        ]);

        dynamic slideNumPh = new ExpandoObject();
        slideNumPh.HasTextFrame = -1;
        slideNumPh.TextFrame = new ExpandoObject();
        slideNumPh.TextFrame.HasText = -1;
        slideNumPh.TextFrame.TextRange = new ExpandoObject();
        slideNumPh.TextFrame.TextRange.Text = "1";
        slideNumPh.PlaceholderFormat = new ExpandoObject();
        slideNumPh.PlaceholderFormat.Type = 13; // ppPlaceholderSlideNumber -> skip

        dynamic noteBody = new ExpandoObject();
        noteBody.HasTextFrame = -1;
        noteBody.TextFrame = new ExpandoObject();
        noteBody.TextFrame.HasText = -1;
        noteBody.TextFrame.TextRange = new ExpandoObject();
        noteBody.TextFrame.TextRange.Text = "Nhớ nhấn mạnh mức tăng trưởng 18%";
        noteBody.PlaceholderFormat = new ExpandoObject();
        noteBody.PlaceholderFormat.Type = 2;

        dynamic comment1 = new ExpandoObject();
        comment1.Author = "Minh";
        comment1.Text = "Cập nhật số liệu tháng 9";

        dynamic link1 = new ExpandoObject();
        link1.TextToDisplay = "Tài liệu gốc";
        link1.Address = "https://example.com/q3";

        dynamic slide1 = new ExpandoObject();
        slide1.SlideID = 101;
        slide1.SlideIndex = 1;
        slide1.SlideShowTransition = new ExpandoObject();
        slide1.SlideShowTransition.Hidden = 0;
        slide1.Shapes = new FakePptShapes([textBox, groupShape, tableShape, smartShape, pptChartShape], titleText: "Trang Bìa");
        slide1.NotesPage = new ExpandoObject();
        slide1.NotesPage.Shapes = new OneBasedList<object>([slideNumPh, noteBody]);
        slide1.Comments = new OneBasedList<object>([comment1]);
        slide1.Hyperlinks = new OneBasedList<object>([link1]);

        dynamic slide2 = new ExpandoObject();
        slide2.SlideID = 102;
        slide2.SlideIndex = 2;
        slide2.SlideShowTransition = new ExpandoObject();
        slide2.SlideShowTransition.Hidden = -1;
        slide2.Shapes = new FakePptShapes([], titleText: "Phụ lục nội bộ");
        slide2.NotesPage = new ExpandoObject();
        slide2.NotesPage.Shapes = new OneBasedList<object>([]);

        dynamic slide3 = new ExpandoObject();
        slide3.SlideID = 103;
        slide3.SlideIndex = 3;
        slide3.SlideShowTransition = new ExpandoObject();
        slide3.SlideShowTransition.Hidden = 0;
        slide3.Shapes = new FakePptShapes([], titleText: "Kết luận");
        slide3.NotesPage = new ExpandoObject();
        slide3.NotesPage.Shapes = new OneBasedList<object>([]);

        dynamic pres = new ExpandoObject();
        pres.Name = "Deck.pptx";
        pres.FullName = @"D:\Deck.pptx";
        pres.Path = @"D:\";
        pres.Slides = new OneBasedList<object>([slide1, slide2, slide3]);
        pres.SectionProperties = new FakePptSections([("Mở đầu", 1), ("Tổng kết", 3)]);

        dynamic view = new ExpandoObject();
        view.Slide = slide1;
        dynamic sel = new ExpandoObject();
        sel.Type = 2; // ppSelectionShapes
        sel.ShapeRange = new OneBasedList<object>([tableShape]);
        dynamic window = new ExpandoObject();
        window.Presentation = pres;
        window.View = view;
        window.Selection = sel;

        var (ctx, pin) = await RunSta(async () =>
        {
            var adapter = new PowerPointAdapter(new ExpandoObject(), new Control(), (object)window);
            return (await adapter.GetDocumentContextAsync(), await adapter.CaptureCurrentSelectionAsync());
        });

        Assert.Contains("Nội dung bên trong Group", ctx);
        Assert.Contains("Bảng Chi Phí (2x2)", ctx);
        Assert.Contains("Hạng mục | Ngân sách", ctx);
        Assert.Contains("Bước 1: Thu thập", ctx);
        Assert.Contains("Kiểm tra số liệu", ctx);
        Assert.Contains("Doanh thu theo quý", ctx);
        Assert.Contains("Nhớ nhấn mạnh mức tăng trưởng 18%", ctx);
        Assert.Contains("Cập nhật số liệu tháng 9", ctx);
        Assert.Contains("https://example.com/q3", ctx);
        Assert.Contains("Mở đầu (từ Slide 1)", ctx);
        Assert.Contains("Slide 2 [ẨN]: \"Phụ lục nội bộ\"", ctx);
        Assert.Contains("Slide 3: \"Kết luận\"", ctx);

        Assert.NotNull(pin);
        Assert.Contains("Máy chủ | 120M", pin!.Text);
        Assert.True(pin.WordCount > 0);
    }

    public sealed class FakePptSections
    {
        private readonly List<(string Name, int First)> _sections;
        public FakePptSections(List<(string, int)> sections) => _sections = sections;
        public int Count => _sections.Count;
        public string Name(int oneBased) => _sections[oneBased - 1].Name;
        public int FirstSlide(int oneBased) => _sections[oneBased - 1].First;
    }

    public sealed class FakePptShapes : IEnumerable<object>
    {
        private readonly List<object> _items;
        private readonly string? _title;
        public FakePptShapes(IEnumerable<object> items, string? titleText = null)
        {
            _items = items.ToList();
            _title = titleText;
        }
        public int Count => _items.Count;
        public object this[int idx] => _items[idx - 1];
        public int HasTitle => string.IsNullOrEmpty(_title) ? 0 : -1;
        public object Title
        {
            get
            {
                dynamic t = new ExpandoObject();
                t.TextFrame = new ExpandoObject();
                t.TextFrame.TextRange = new ExpandoObject();
                t.TextFrame.TextRange.Text = _title ?? string.Empty;
                return t;
            }
        }
        public IEnumerator<object> GetEnumerator() => _items.GetEnumerator();
        IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
    }

    public sealed class FakePptTableShape
    {
        private readonly string[,] _cells;
        public FakePptTableShape(string name, string[,] cells)
        {
            Name = name;
            _cells = cells;
            Table = new FakePptTable(cells);
        }
        public string Name { get; }
        public int Type => 19;
        public int HasTextFrame => 0;
        public int HasTable => -1;
        public int HasSmartArt => 0;
        public int HasChart => 0;
        public FakePptTable Table { get; }
    }

    public sealed class FakePptTable
    {
        private readonly string[,] _cells;
        public FakePptTable(string[,] cells) => _cells = cells;
        public CountObj Rows => new(_cells.GetLength(0));
        public CountObj Columns => new(_cells.GetLength(1));
        public object Cell(int r, int c)
        {
            dynamic cell = new ExpandoObject();
            cell.Shape = new ExpandoObject();
            cell.Shape.TextFrame = new ExpandoObject();
            cell.Shape.TextFrame.TextRange = new ExpandoObject();
            cell.Shape.TextFrame.TextRange.Text = _cells[r - 1, c - 1];
            return cell;
        }
    }

    public sealed record CountObj(int Count);

    public sealed class FakeChartShape
    {
        public FakeChartShape(string name, string title, int chartType, (string Name, string Formula)[] series)
        {
            Name = name;
            Chart = new FakeChartObj(title, chartType, series);
        }
        public string Name { get; }
        public int Type => 3;
        public int HasTextFrame => 0;
        public int HasTable => 0;
        public int HasSmartArt => 0;
        public int HasChart => -1;
        public FakeChartObj Chart { get; }
    }

    public sealed class FakeChartObj
    {
        private readonly List<object> _series;
        public FakeChartObj(string title, int chartType, (string Name, string Formula)[] series)
        {
            HasTitle = !string.IsNullOrEmpty(title);
            ChartTitle = new ExpandoObject();
            ChartTitle.Text = title;
            ChartType = chartType;
            _series = series.Select(s =>
            {
                dynamic o = new ExpandoObject();
                o.Name = s.Name;
                o.Formula = s.Formula;
                return (object)o;
            }).ToList();
        }
        public bool HasTitle { get; }
        public dynamic ChartTitle { get; }
        public int ChartType { get; }
        /// <summary>The document summary must never call this (rule R5: it kills Word on a linked chart).</summary>
        public int SeriesCollectionCalls { get; private set; }
        public OneBasedList<object> SeriesCollection() { SeriesCollectionCalls++; return new(_series); }
        public object SeriesCollection(int idx) { SeriesCollectionCalls++; return _series[idx - 1]; }
    }

    // ---------------------------------------------------------------- Word

    [Fact]
    public async Task Word_GetDocumentContextAndPin_ReadHeadersNotesCommentsRevisionsTextBoxesSmartArtChartsEquationsAndMergedTables()
    {
        dynamic p1 = new ExpandoObject();
        p1.Next = (Func<object?>)(() => null);
        p1.OutlineLevel = 1;
        p1.Range = new ExpandoObject();
        p1.Range.Text = "Mở đầu báo cáo\r";
        p1.Range.Start = 0;
        p1.Range.ListFormat = new ExpandoObject();
        p1.Range.ListFormat.ListString = "1.";

        var mergedWordTable = new FakeWordTable(
            new string?[,] { { "Cột A", null, "Cột C" }, { "R2A", "R2B", "R2C" } },
            mergedThrowAt: (1, 2));

        dynamic hfPrimary = new ExpandoObject();
        hfPrimary.Exists = true;
        hfPrimary.Range = new ExpandoObject();
        hfPrimary.Range.Text = "Tiêu đề đầu trang Công ty X\r";
        dynamic ftPrimary = new ExpandoObject();
        ftPrimary.Exists = true;
        ftPrimary.Range = new ExpandoObject();
        ftPrimary.Range.Text = "Trang nội bộ\r";
        dynamic sec1 = new ExpandoObject();
        sec1.Headers = new OneBasedList<object>([hfPrimary]);
        sec1.Footers = new OneBasedList<object>([ftPrimary]);

        dynamic fn1 = new ExpandoObject();
        fn1.Range = new ExpandoObject();
        fn1.Range.Text = "Nguồn số liệu từ Cục Thống kê.\r";
        dynamic en1 = new ExpandoObject();
        en1.Range = new ExpandoObject();
        en1.Range.Text = "Phụ lục tham khảo cuối bài.\r";

        dynamic cm1 = new ExpandoObject();
        cm1.Author = "Lan";
        cm1.Scope = new ExpandoObject();
        cm1.Scope.Text = "Mở đầu báo cáo";
        cm1.Range = new ExpandoObject();
        cm1.Range.Text = "Cần viết rõ hơn phần kết luận";

        dynamic rev1 = new ExpandoObject();
        rev1.Type = 2; // Delete
        rev1.Author = "Huy";
        rev1.Range = new ExpandoObject();
        rev1.Range.Text = "câu cũ đã bỏ";

        dynamic tbShape = new ExpandoObject();
        tbShape.Name = "CalloutBox";
        tbShape.Type = 17;
        tbShape.HasChart = 0;
        tbShape.HasSmartArt = 0;
        tbShape.TextFrame = new ExpandoObject();
        tbShape.TextFrame.HasText = -1;
        tbShape.TextFrame.TextRange = new ExpandoObject();
        tbShape.TextFrame.TextRange.Text = "Lưu ý quan trọng trong TextBox\r";

        dynamic smartNode = new ExpandoObject();
        smartNode.Level = 1;
        smartNode.TextFrame2 = new ExpandoObject();
        smartNode.TextFrame2.TextRange = new ExpandoObject();
        smartNode.TextFrame2.TextRange.Text = "Quy trình phê duyệt";
        dynamic wordSmartShape = new ExpandoObject();
        wordSmartShape.Type = 15;
        wordSmartShape.HasChart = 0;
        wordSmartShape.HasSmartArt = -1;
        wordSmartShape.SmartArt = new ExpandoObject();
        wordSmartShape.SmartArt.AllNodes = new OneBasedList<object>([smartNode]);

        var wordChart = new FakeChartShape("Chart1", "Tăng trưởng", 4, [("Series 1", "=SERIES(,,1)")]);

        dynamic omath1 = new ExpandoObject();
        omath1.Range = new ExpandoObject();
        omath1.Range.Text = "E = mc^2";

        dynamic hl1 = new ExpandoObject();
        hl1.TextToDisplay = "Website";
        hl1.Address = "https://example.org";

        dynamic cc1 = new ExpandoObject();
        cc1.Title = "Ngày ký";
        cc1.Range = new ExpandoObject();
        cc1.Range.Text = "27/11/2026";

        dynamic doc = new ExpandoObject();
        doc.Name = "HopDong.docx";
        doc.FullName = @"D:\HopDong.docx";
        doc.Path = @"D:\";
        doc.Paragraphs = new OneBasedList<object>([p1]);
        // Word's heading list (one call for all headings): items carry the list number, deeper levels are indented.
        doc.GetCrossReferenceItems = (Func<int, object>)(_ => new[] { "1. Mở đầu báo cáo" });
        doc.Tables = new OneBasedList<object>([mergedWordTable]);
        doc.Sections = new OneBasedList<object>([sec1]);
        doc.Footnotes = new OneBasedList<object>([fn1]);
        doc.Endnotes = new OneBasedList<object>([en1]);
        doc.Comments = new OneBasedList<object>([cm1]);
        doc.TrackRevisions = true;
        doc.Revisions = new OneBasedList<object>([rev1]);
        doc.Shapes = new OneBasedList<object>([tbShape]);
        doc.InlineShapes = new OneBasedList<object>([wordSmartShape, wordChart]);
        doc.OMaths = new OneBasedList<object>([omath1]);
        doc.Hyperlinks = new OneBasedList<object>([hl1]);
        doc.ContentControls = new OneBasedList<object>([cc1]);
        doc.Fields = new OneBasedList<object>([new object()]);
        doc.Bookmarks = new FakeThrowingBookmarks();

        dynamic selRange = new FakeWordTableSelectionRange(mergedWordTable);
        dynamic sel = new ExpandoObject();
        sel.Text = "Cột A\r\a";
        sel.Range = selRange;
        sel.InlineShapes = new OneBasedList<object>([]);
        sel.ShapeRange = new OneBasedList<object>([]);

        dynamic win = new ExpandoObject();
        win.Document = doc;
        win.Selection = sel;

        var (ctx, pin) = await RunSta(async () =>
        {
            var adapter = new WordAdapter(new ExpandoObject(), new Control(), (object)win);
            return (await adapter.GetDocumentContextAsync(), await adapter.CaptureCurrentSelectionAsync());
        });

        Assert.Contains("1. Mở đầu báo cáo", ctx);
        Assert.Contains("[Bảng 1: 2x3]", ctx);
        Assert.Contains("Tiêu đề đầu trang Công ty X", ctx);
        Assert.Contains("Nguồn số liệu từ Cục Thống kê", ctx);
        Assert.Contains("Phụ lục tham khảo cuối bài", ctx);
        Assert.Contains("Lan (về \"Mở đầu báo cáo\"): Cần viết rõ hơn phần kết luận", ctx);
        Assert.Contains("[Xóa] Huy: \"câu cũ đã bỏ\"", ctx);
        Assert.Contains("Lưu ý quan trọng trong TextBox", ctx);
        Assert.Contains("Quy trình phê duyệt", ctx);
        Assert.Contains("Tăng trưởng", ctx);
        Assert.Equal(0, wordChart.Chart.SeriesCollectionCalls);
        Assert.Contains("E = mc^2", ctx);
        Assert.Contains("https://example.org", ctx);
        Assert.Contains("[Ngày ký]: 27/11/2026", ctx);

        // Merged cell table pin + Bookmarks.Add throwing (like inside a TextBox) must still succeed!
        Assert.NotNull(pin);
        Assert.NotNull(pin!.StructuredContent);
        Assert.Contains("<td>Cột A</td>", pin.StructuredContent);
        Assert.Contains("<td>Cột C</td>", pin.StructuredContent);
    }

    public sealed class FakeThrowingBookmarks
    {
        public bool Exists(string name) => false;
        public void Add(string name, object range) => throw new COMException("Bookmarks cannot be added inside a TextBox.");
    }

    public sealed class FakeWordTableSelectionRange
    {
        private readonly FakeWordTable _table;
        public FakeWordTableSelectionRange(FakeWordTable table) => _table = table;
        public string Text => "Cột A";
        public int Start => 0;
        public int End => 5;
        public object Information(int code) => code == 12; // wdWithInTable = true
        public OneBasedList<object> Tables => new([_table]);
        public OneBasedList<object> InlineShapes => new([]);
        public OneBasedList<object> OMaths => new([new object()]);
    }

    public sealed class FakeWordTable
    {
        private readonly string?[,] _data;
        private readonly (int Row, int Col) _throwAt;
        public FakeWordTable(string?[,] data, (int Row, int Col) mergedThrowAt)
        {
            _data = data;
            _throwAt = mergedThrowAt;
        }
        public CountObj Rows => new(_data.GetLength(0));
        public CountObj Columns => new(_data.GetLength(1));
        public CountObj Tables => new(0);
        public object Cell(int r, int c)
        {
            if ((r, c) == _throwAt)
            {
                throw new COMException("The requested member of the collection does not exist (merged cell).");
            }

            dynamic cell = new ExpandoObject();
            cell.Range = new ExpandoObject();
            cell.Range.Text = (_data[r - 1, c - 1] ?? string.Empty) + "\r\a";
            cell.Range.Start = r * 100 + c;
            return cell;
        }
    }

    // ---------------------------------------------------------------- Excel & Toolkit

    [Fact]
    public void ExcelFormatters_FormatDatesDecimalsAndComErrors()
    {
        var dateOnly = new DateTime(2026, 11, 27);
        var dateTime = new DateTime(2026, 11, 27, 14, 30, 5);

        Assert.Equal("2026-11-27", ExcelAdapter.FormatCellValue(dateOnly, singleLine: true));
        Assert.Equal("2026-11-27 14:30:05", ExcelAdapter.FormatCellValue(dateTime, singleLine: true));
        Assert.Equal("12345.67", ExcelAdapter.FormatCellValue(12345.67m, singleLine: true));
        Assert.Equal("#DIV/0!", ExcelAdapter.FormatCellValue(-2146826281, singleLine: true));
        Assert.Equal("#REF!", ExcelAdapter.FormatCellValue(-2146826265, singleLine: true));
        Assert.Equal("#N/A", ExcelAdapter.FormatCellValue(-2146826246, singleLine: true));

        Assert.Equal("2026-11-27", ExcelScriptToolkit.FormatScalar(dateOnly));
        Assert.Equal("2026-11-27 14:30:05", ExcelScriptToolkit.FormatScalar(dateTime));
        Assert.Equal("99.95", ExcelScriptToolkit.FormatScalar(99.95m));
    }

    [Fact]
    public async Task Excel_GetDocumentContext_ReadsHiddenSheetsChartSheetsFiltersPivotsListObjectsCommentsNamedRangesAndFormatConditions()
    {
        var gridValues = new object?[,]
        {
            { "Ngày", "Doanh thu" },
            { new DateTime(2026, 11, 27), 1500.5 }
        };

        dynamic hiddenSheet = new FakeExcelSheet("BaoCaoAn", new object?[,] { { "A" } }, visible: 0, protectContents: true);
        dynamic mainSheet = new FakeExcelSheet("TongHop", gridValues, visible: -1, protectContents: false)
        {
            HiddenRows = [2],
            HasAutoFilter = true,
            FilterMode = true,
            ActiveFilterCols = [1],
            Pivots = [("PivotDoanhThu", "F1:H10", ["KhuVuc", "TongTien"])],
            Tables = [("tblBanHang", "A1:B2", ["Ngày", "Doanh thu"], true)],
            CommentsList = [("B2", "An", "Kiểm tra lại doanh thu tháng 11")],
            ThreadedCommentsList = [("A2", "Bình", "Đã chốt ngày giao")],
            ShapesList = [("NoteBox", 17, "Lưu ý tỷ giá cố định")],
            FormatConditionRanges = ["B2:B20"],
            LinksList = [("A1", "https://example.com/sales")]
        };

        dynamic chartSheet = new ExpandoObject();
        chartSheet.Name = "BieuDoTong";

        dynamic pinInternal = new ExpandoObject();
        pinInternal.Name = "_OfficeAiPin_12345678";
        pinInternal.RefersTo = "=TongHop!$A$1";
        dynamic userNamed = new ExpandoObject();
        userNamed.Name = "TyGiaUSD";
        userNamed.RefersTo = "=TongHop!$Z$1";

        dynamic wb = new ExpandoObject();
        wb.Name = "Sales.xlsx";
        wb.FullName = @"D:\Sales.xlsx";
        wb.Path = @"D:\";
        wb.Worksheets = new OneBasedList<object>([mainSheet, hiddenSheet]);
        wb.Charts = new OneBasedList<object>([chartSheet]);
        wb.ActiveSheet = mainSheet;
        wb.Names = new OneBasedList<object>([pinInternal, userNamed]);

        dynamic win = new ExpandoObject();
        win.Parent = wb;

        var ctx = await RunSta(async () =>
        {
            var adapter = new ExcelAdapter(new ExpandoObject(), new Control(), (object)win);
            return await adapter.GetDocumentContextAsync();
        });

        Assert.Contains("BaoCaoAn (1x1, ẨN, KHÓA)", ctx);
        Assert.Contains("Chart Sheet độc lập (1): BieuDoTong", ctx);
        Assert.Contains("Hàng 2 [ẨN]: 2026-11-27 | 1500.5", ctx);
        Assert.Contains("AutoFilter trên TongHop: A1:B2 (đang lọc tại cột thứ: 1)", ctx);
        Assert.Contains("PivotTable trên TongHop (1):", ctx);
        Assert.Contains("PivotDoanhThu (F1:H10)", ctx);
        Assert.Contains("tblBanHang (A1:B2) [Có dòng Totals]", ctx);
        Assert.Contains("B2 (An): Kiểm tra lại doanh thu tháng 11", ctx);
        Assert.Contains("A2 (Bình): Đã chốt ngày giao", ctx);
        Assert.Contains("[NoteBox]: Lưu ý tỷ giá cố định", ctx);
        Assert.Contains("TyGiaUSD = =TongHop!$Z$1", ctx);
        Assert.DoesNotContain("_OfficeAiPin_12345678", ctx);
        Assert.Contains("Conditional Formatting", ctx);
        Assert.Contains("Hyperlinks trên TongHop (1): A1 -> https://example.com/sales", ctx);

        // Verify ExcelScriptToolkit.InspectSheetMetadata & multi-area FindFormulaErrors
        var toolkit = new ExcelScriptToolkit(new ExpandoObject(), isReadOnly: true, workbook: (object)wb);
        string meta = toolkit.InspectSheetMetadata((object)wb);
        Assert.Contains("BaoCaoAn", meta);
        Assert.Contains("PivotTable: PivotDoanhThu", meta);
        Assert.Contains("ListObject: tblBanHang", meta);
        Assert.Contains("TyGiaUSD==TongHop!$Z$1", meta);

        var sheetTyped = (FakeExcelSheet)mainSheet;
        var area1 = new FakeExcelRange(sheetTyped, 1, 1, new object?[,] { { -2146826281 } }, new object?[,] { { "=1/0" } });
        var area2 = new FakeExcelRange(sheetTyped, 5, 3, new object?[,] { { -2146826265 } }, new object?[,] { { "=#REF!" } });
        var multiArea = new FakeMultiAreaRange(sheetTyped, [area1, area2]);
        string errReport = toolkit.FindFormulaErrors((object)multiArea);
        Assert.Contains("TongHop!A1 (_excel_row=1) | #DIV/0!", errReport);
        Assert.Contains("TongHop!C5 (_excel_row=5) | #REF!", errReport);
    }

    public sealed class FakeExcelSheet
    {
        public FakeExcelSheet(string name, object?[,] grid, int visible, bool protectContents)
        {
            Name = name;
            Visible = visible;
            ProtectContents = protectContents;
            UsedRange = new FakeExcelRange(this, 1, 1, grid, null);
        }

        public string Name { get; }
        public int Visible { get; }
        public bool ProtectContents { get; }
        public FakeExcelRange UsedRange { get; }
        public HashSet<int> HiddenRows { get; init; } = [];
        public bool HasAutoFilter { get; init; }
        public bool AutoFilterMode => HasAutoFilter;
        public bool FilterMode { get; init; }
        public List<int> ActiveFilterCols { get; init; } = [];
        public List<(string Name, string Addr, string[] Fields)> Pivots { get; init; } = [];
        public List<(string Name, string Addr, string[] Cols, bool ShowTotals)> Tables { get; init; } = [];
        public List<(string Addr, string Author, string Text)> CommentsList { get; init; } = [];
        public List<(string Addr, string Author, string Text)> ThreadedCommentsList { get; init; } = [];
        public List<(string Name, int Type, string Text)> ShapesList { get; init; } = [];
        public List<string> FormatConditionRanges { get; init; } = [];
        public List<(string Addr, string Url)> LinksList { get; init; } = [];

        public FakeExcelRowsIndexer Rows => new(HiddenRows);

        public object AutoFilter
        {
            get
            {
                dynamic af = new ExpandoObject();
                af.Range = new ExpandoObject();
                af.Range.Address = new FakeAddressIndexer("A1:B2");
                af.Filters = new OneBasedList<object>(ActiveFilterCols.Select(c =>
                {
                    dynamic f = new ExpandoObject();
                    f.On = true;
                    return (object)f;
                }));
                return af;
            }
        }

        public object ChartObjects() => new OneBasedList<object>([]);

        public object PivotTables() => new OneBasedList<object>(Pivots.Select(p => BuildPivot(p)));
        public object PivotTables(int idx) => BuildPivot(Pivots[idx - 1]);

        private static object BuildPivot((string Name, string Addr, string[] Fields) p)
        {
            dynamic pt = new ExpandoObject();
            pt.Name = p.Name;
            pt.TableRange2 = new ExpandoObject();
            pt.TableRange2.Address = new FakeAddressIndexer(p.Addr);
            pt.VisibleFields = new OneBasedList<object>(p.Fields.Select(f =>
            {
                dynamic pf = new ExpandoObject();
                pf.Name = f;
                return (object)pf;
            }));
            return pt;
        }

        public object ListObjects => new OneBasedList<object>(Tables.Select(t =>
        {
            dynamic lo = new ExpandoObject();
            lo.Name = t.Name;
            lo.ShowTotals = t.ShowTotals;
            lo.Range = new ExpandoObject();
            lo.Range.Address = new FakeAddressIndexer(t.Addr);
            lo.ListColumns = new OneBasedList<object>(t.Cols.Select(c =>
            {
                dynamic lc = new ExpandoObject();
                lc.Name = c;
                return (object)lc;
            }));
            return (object)lo;
        }));

        public object Comments => new OneBasedList<object>(CommentsList.Select(cm => new FakeExcelComment(cm.Addr, cm.Author, cm.Text)));

        public object CommentsThreaded => new OneBasedList<object>(ThreadedCommentsList.Select(tc =>
        {
            dynamic o = new ExpandoObject();
            o.Parent = new ExpandoObject();
            o.Parent.Address = new FakeAddressIndexer(tc.Addr);
            o.Author = new ExpandoObject();
            o.Author.Name = tc.Author;
            o.Text = tc.Text;
            return (object)o;
        }));

        public object Shapes => new OneBasedList<object>(ShapesList.Select(s =>
        {
            dynamic shp = new ExpandoObject();
            shp.Name = s.Name;
            shp.Type = s.Type;
            shp.HasSmartArt = 0;
            shp.TextFrame2 = new ExpandoObject();
            shp.TextFrame2.HasText = -1;
            shp.TextFrame2.TextRange = new ExpandoObject();
            shp.TextFrame2.TextRange.Text = s.Text;
            return (object)shp;
        }));

        public object Hyperlinks => new OneBasedList<object>(LinksList.Select(l =>
        {
            dynamic hl = new ExpandoObject();
            hl.Range = new ExpandoObject();
            hl.Range.Address = new FakeAddressIndexer(l.Addr);
            hl.Address = l.Url;
            return (object)hl;
        }));
    }

    public sealed class FakeExcelComment
    {
        private readonly string _text;
        public FakeExcelComment(string addr, string author, string text)
        {
            Parent = new ExpandoObject();
            Parent.Address = new FakeAddressIndexer(addr);
            Author = author;
            _text = text;
        }
        public dynamic Parent { get; }
        public string Author { get; }
        public string Text() => _text;
    }

    public sealed class FakeExcelRowsIndexer
    {
        private readonly HashSet<int> _hidden;
        public FakeExcelRowsIndexer(HashSet<int> hidden) => _hidden = hidden;
        public object this[int row]
        {
            get
            {
                dynamic r = new ExpandoObject();
                r.Hidden = _hidden.Contains(row);
                return r;
            }
        }
    }

    public sealed class FakeAddressIndexer
    {
        private readonly string _addr;
        public FakeAddressIndexer(string addr) => _addr = addr;
        public string this[bool rAbs, bool cAbs] => _addr;
    }

    public sealed class FakeExcelRange
    {
        private readonly object?[,] _values;
        private readonly object?[,]? _formulas;
        public FakeExcelRange(FakeExcelSheet ws, int row, int col, object?[,] values, object?[,]? formulas)
        {
            Worksheet = ws;
            Row = row;
            Column = col;
            _values = values;
            _formulas = formulas;
            Rows = new CountObj(values.GetLength(0));
            Columns = new CountObj(values.GetLength(1));
            Address = new FakeAddressIndexer($"R{row}C{col}");
        }
        public FakeExcelSheet Worksheet { get; }
        public int Row { get; }
        public int Column { get; }
        public CountObj Rows { get; }
        public CountObj Columns { get; }
        public FakeAddressIndexer Address { get; }
        public OneBasedList<FakeExcelRange> Areas => new([this]);
        public object Value => _values.Length == 1 ? _values[0, 0]! : _values;
        public object Value2 => _values.Length == 1 ? _values[0, 0]! : _values;
        public object Formula => _formulas is null ? string.Empty : (_formulas.Length == 1 ? _formulas[0, 0]! : _formulas);
        public FakeExcelRange Resize => this;
        public FakeExcelRange this[int r, int c] => this;
        public FakeExcelCellsIndexer Cells => new(this);
        public object FormatConditions => new OneBasedList<object>(Worksheet.FormatConditionRanges.Select(a =>
        {
            dynamic fc = new ExpandoObject();
            fc.AppliesTo = new ExpandoObject();
            fc.AppliesTo.Address = new FakeAddressIndexer(a);
            return (object)fc;
        }));
    }

    public sealed class FakeExcelCellsIndexer
    {
        private readonly FakeExcelRange _owner;
        public FakeExcelCellsIndexer(FakeExcelRange owner) => _owner = owner;
        public FakeExcelRange this[int r, int c] => _owner;
    }

    public sealed class FakeMultiAreaRange
    {
        public FakeMultiAreaRange(FakeExcelSheet ws, FakeExcelRange[] areas)
        {
            Worksheet = ws;
            Areas = new OneBasedList<FakeExcelRange>(areas);
        }
        public FakeExcelSheet Worksheet { get; }
        public OneBasedList<FakeExcelRange> Areas { get; }
        public FakeAddressIndexer Address => new("A1,C5");
    }

    // ---------------------------------------------------------------- PromptBuilder

    [Fact]
    public void PromptBuilder_IncludesInspectSheetMetadataAndNewComHintsUnder24KBytes()
    {
        Assert.Contains("xl.InspectSheetMetadata(", PromptBuilder.ExcelToolkitReference);
        Assert.Contains("xl.InspectSheetMetadata(", PromptBuilder.BuildExcelAdvancedSkill());

        foreach (var app in new[] { OfficeAppType.Word, OfficeAppType.Excel, OfficeAppType.PowerPoint })
        {
            foreach (var toolMode in new[] { true, false })
            {
                var rules = PromptBuilder.BuildRules(app, toolMode);
                Assert.True(Encoding.UTF8.GetByteCount(rules) < 24_000, $"{app} toolMode={toolMode} exceeded 24KB");
            }
        }

        Assert.Contains("GroupItems", PromptBuilder.BuildRules(OfficeAppType.PowerPoint, true));
        Assert.Contains("OMaths", PromptBuilder.BuildRules(OfficeAppType.Word, true));
    }

    // ---------------------------------------------------------------- Multi-Shape & Shape Inspector

    private static void WriteSolidPng(string path, int width, int height, Color bg, Action<Graphics>? paint = null)
    {
        using var bmp = new Bitmap(width, height, PixelFormat.Format32bppArgb);
        using (var g = Graphics.FromImage(bmp))
        {
            g.Clear(bg);
            paint?.Invoke(g);
        }

        bmp.Save(path, ImageFormat.Png);
    }

    [Fact]
    public void OfficeShapeInspector_DescribesGeometryColorsConnectorsGroupsAndRotationBounds()
    {
        Assert.Equal("#22C55E", OfficeShapeInspector.OleRgbToHex(0x005EC522));
        Assert.Equal("#FF0000", OfficeShapeInspector.OleRgbToHex(0x000000FF));

        dynamic boxA = new ExpandoObject();
        boxA.Name = "Box A";
        boxA.Type = 1; // AutoShape
        boxA.AutoShapeType = 5; // RoundedRectangle
        boxA.Left = 10.0;
        boxA.Top = 20.0;
        boxA.Width = 100.0;
        boxA.Height = 40.0;
        boxA.Rotation = 0.0;
        boxA.Fill = new ExpandoObject();
        boxA.Fill.Visible = -1;
        boxA.Fill.ForeColor = new ExpandoObject();
        boxA.Fill.ForeColor.RGB = 0x005EC522; // #22C55E
        boxA.Line = new ExpandoObject();
        boxA.Line.Visible = 0; // line=none
        boxA.TopLeftCell = new ExpandoObject();
        boxA.TopLeftCell.Address = new FakeAddressIndexer("B2");
        boxA.BottomRightCell = new ExpandoObject();
        boxA.BottomRightCell.Address = new FakeAddressIndexer("E8");

        dynamic boxB = new ExpandoObject();
        boxB.Name = "Box B";
        boxB.Type = 1;
        boxB.Fill = new ExpandoObject();
        boxB.Fill.Visible = 0; // fill=none

        dynamic connector = new ExpandoObject();
        connector.Name = "Connector 1";
        connector.Type = 9; // Line
        connector.Connector = -1;
        connector.ConnectorFormat = new ExpandoObject();
        connector.ConnectorFormat.BeginConnected = -1;
        connector.ConnectorFormat.BeginConnectedShape = boxA;
        connector.ConnectorFormat.EndConnected = -1;
        connector.ConnectorFormat.EndConnectedShape = boxB;

        dynamic childText = new ExpandoObject();
        childText.Name = "InnerLabel";
        childText.Type = 17;
        childText.HasTextFrame = -1;
        childText.TextFrame = new ExpandoObject();
        childText.TextFrame.HasText = -1;
        childText.TextFrame.TextRange = new ExpandoObject();
        childText.TextFrame.TextRange.Text = "Nhãn bên trong Group";

        dynamic group = new ExpandoObject();
        group.Name = "GroupedCard";
        group.Type = 6; // Group
        group.GroupItems = new OneBasedList<object>([childText]);

        var meta = OfficeShapeInspector.DescribeShapeRange(
            new OneBasedList<object>([boxA, boxB, connector, group]),
            OfficeAppType.Excel);

        Assert.Contains("RoundedRectangle", meta);
        Assert.Contains("#22C55E", meta);
        Assert.Contains("line=none", meta);
        Assert.Contains("fill=none", meta);
        Assert.Contains("cells=B2:E8", meta);
        Assert.Contains("connects: Box A -> Box B", meta);
        Assert.Contains("InnerLabel", meta);
        Assert.Contains("Nhãn bên trong Group", meta);

        dynamic rotated = new ExpandoObject();
        rotated.Name = "Rotated";
        rotated.Left = 100.0;
        rotated.Top = 50.0;
        rotated.Width = 100.0;
        rotated.Height = 40.0;
        rotated.Rotation = 90.0;

        var bounds = OfficeShapeInspector.ComputeUnionBoundsPt([(object)rotated]);
        Assert.NotNull(bounds);
        Assert.InRange(bounds!.Width, 39.99, 40.01);
        Assert.InRange(bounds.Height, 99.99, 100.01);
        Assert.InRange(bounds.Left, 129.99, 130.01);
        Assert.InRange(bounds.Top, 19.99, 20.01);
    }

    [Fact]
    public void OfficeImageNormalizer_NormalizeCroppedRegionFromFile_CropsExactSubRegion()
    {
        var tempPath = Path.Combine(Path.GetTempPath(), $"officeai_crop_test_{Guid.NewGuid():N}.png");
        try
        {
            WriteSolidPng(tempPath, 200, 100, Color.FromArgb(11, 26, 14), g =>
            {
                using var greenBrush = new SolidBrush(Color.FromArgb(34, 197, 94));
                g.FillRectangle(greenBrush, 100, 20, 60, 60);
                using var blackPen = new Pen(Color.FromArgb(10, 10, 10), 4f);
                g.DrawLine(blackPen, 115, 50, 145, 50);
            });

            var cropped = OfficeImageNormalizer.NormalizeCroppedRegionFromFile(
                tempPath,
                0.5,
                0.2,
                0.8,
                0.8,
                "crop-1",
                "Test crop",
                "UnitTestCrop");

            Assert.NotNull(cropped);
            Assert.Equal(60, cropped!.Width);
            Assert.Equal(60, cropped.Height);
            Assert.Equal("UnitTestCrop", cropped.SourceKind);

            var rawBytes = Convert.FromBase64String(cropped.Base64Data);
            using var ms = new MemoryStream(rawBytes);
            using var outBmp = new Bitmap(ms);
            var cornerGreen = outBmp.GetPixel(10, 10);
            Assert.InRange(cornerGreen.R, 28, 40);
            Assert.InRange(cornerGreen.G, 190, 205);
            Assert.InRange(cornerGreen.B, 88, 100);
        }
        finally
        {
            try { if (File.Exists(tempPath)) File.Delete(tempPath); } catch { }
        }
    }

    public sealed class FakeExportablePptSlide
    {
        public FakeExportablePptSlide(int slideId, int slideIndex, object shapes)
        {
            SlideID = slideId;
            SlideIndex = slideIndex;
            Shapes = shapes;
        }
        public int SlideID { get; }
        public int SlideIndex { get; }
        public object Shapes { get; }
        public void Export(string path, string filter, int width, int height)
        {
            WriteSolidPng(path, width, height, Color.FromArgb(11, 26, 14), g =>
            {
                using var greenBrush = new SolidBrush(Color.FromArgb(34, 197, 94));
                g.FillRectangle(greenBrush, width / 10, height / 6, width / 4, height / 3);
            });
        }
    }

    public sealed class FakeExportableShapeRange : IEnumerable<object>
    {
        private readonly List<object> _items;
        public FakeExportableShapeRange(IEnumerable<object> items) => _items = items.ToList();
        public int Count => _items.Count;
        [System.Runtime.CompilerServices.IndexerName("ComElement")]
        public object this[int oneBasedIndex] => _items[oneBasedIndex - 1];
        public object Item(int oneBasedIndex) => _items[oneBasedIndex - 1];
        public void Export(string path, int filter, int scaleWidth, int scaleHeight, int exportMode)
        {
            WriteSolidPng(path, 160, 120, Color.FromArgb(34, 197, 94));
        }
        public IEnumerator<object> GetEnumerator() => _items.GetEnumerator();
        IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
    }

    [Fact]
    public async Task PowerPoint_MultiShapeSelection_CropsCompositeFromSlideAndFallsBackWhenOffSlide()
    {
        dynamic logoTile = new ExpandoObject();
        logoTile.Name = "Logo tile";
        logoTile.Type = 1; // AutoShape
        logoTile.AutoShapeType = 5; // RoundedRectangle
        logoTile.Left = 100.0;
        logoTile.Top = 100.0;
        logoTile.Width = 200.0;
        logoTile.Height = 200.0;
        logoTile.HasTextFrame = 0;
        logoTile.HasTable = 0;
        logoTile.HasSmartArt = 0;
        logoTile.HasChart = 0;
        logoTile.Fill = new ExpandoObject();
        logoTile.Fill.Visible = -1;
        logoTile.Fill.ForeColor = new ExpandoObject();
        logoTile.Fill.ForeColor.RGB = 0x005EC522; // #22C55E

        dynamic titleLogo = new ExpandoObject();
        titleLogo.Name = "Title logo";
        titleLogo.Type = 13; // Picture
        titleLogo.Left = 125.0;
        titleLogo.Top = 125.0;
        titleLogo.Width = 150.0;
        titleLogo.Height = 150.0;
        titleLogo.HasTextFrame = 0;
        titleLogo.HasTable = 0;
        titleLogo.HasSmartArt = 0;
        titleLogo.HasChart = 0;

        var onSlideShapes = new FakeExportableShapeRange([logoTile, titleLogo]);
        var slide1 = new FakeExportablePptSlide(101, 1, new FakePptShapes([logoTile, titleLogo]));

        dynamic pres = new ExpandoObject();
        pres.Name = "Deck.pptx";
        pres.FullName = @"D:\Deck.pptx";
        pres.Path = @"D:\";
        pres.Slides = new OneBasedList<object>([slide1]);
        pres.PageSetup = new ExpandoObject();
        pres.PageSetup.SlideWidth = 960.0;
        pres.PageSetup.SlideHeight = 540.0;

        dynamic view = new ExpandoObject();
        view.Slide = slide1;
        dynamic sel = new ExpandoObject();
        sel.Type = 2; // ppSelectionShapes
        sel.ShapeRange = onSlideShapes;
        dynamic win = new ExpandoObject();
        win.Presentation = pres;
        win.View = view;
        win.Selection = sel;

        var onSlidePin = await RunSta(async () =>
        {
            var adapter = new PowerPointAdapter(new ExpandoObject(), new Control(), (object)win);
            return await adapter.CaptureCurrentSelectionAsync();
        });

        Assert.NotNull(onSlidePin);
        Assert.NotNull(onSlidePin!.Images);
        Assert.Single(onSlidePin.Images!);
        Assert.Equal("PowerPointSlideCrop", onSlidePin.Images![0].SourceKind);
        Assert.Contains("2 đối tượng", onSlidePin.LocationLabel);
        Assert.NotNull(onSlidePin.StructuredContent);
        Assert.Contains("Logo tile", onSlidePin.StructuredContent);
        Assert.Contains("RoundedRectangle", onSlidePin.StructuredContent);
        Assert.Contains("#22C55E", onSlidePin.StructuredContent);
        Assert.Contains("Title logo", onSlidePin.StructuredContent);

        // Off-slide multi-shape selection falls back to ShapeRange.Export
        dynamic off1 = new ExpandoObject();
        off1.Name = "OffA";
        off1.Type = 1;
        off1.AutoShapeType = 1;
        off1.Left = -250.0;
        off1.Top = 50.0;
        off1.Width = 100.0;
        off1.Height = 100.0;
        off1.HasTextFrame = 0;

        dynamic off2 = new ExpandoObject();
        off2.Name = "OffB";
        off2.Type = 1;
        off2.AutoShapeType = 9;
        off2.Left = -220.0;
        off2.Top = 70.0;
        off2.Width = 60.0;
        off2.Height = 60.0;
        off2.HasTextFrame = 0;

        sel.ShapeRange = new FakeExportableShapeRange([off1, off2]);

        var offSlidePin = await RunSta(async () =>
        {
            var adapter = new PowerPointAdapter(new ExpandoObject(), new Control(), (object)win);
            return await adapter.CaptureCurrentSelectionAsync();
        });

        Assert.NotNull(offSlidePin);
        Assert.NotNull(offSlidePin!.Images);
        Assert.Single(offSlidePin.Images!);
        Assert.Equal("PowerPointShapeRange", offSlidePin.Images![0].SourceKind);
    }

    [Fact]
    public async Task Word_MultiShapeSelection_ExtractsTextAndMetadataAcrossAllSelectedShapes()
    {
        dynamic anchorRange = new ExpandoObject();
        anchorRange.Start = 0;

        dynamic startBox = new ExpandoObject();
        startBox.Name = "StartBox";
        startBox.Type = 1; // AutoShape
        startBox.AutoShapeType = 5; // RoundedRectangle
        startBox.HasChart = 0;
        startBox.HasSmartArt = 0;
        startBox.Left = 50.0;
        startBox.Top = 40.0;
        startBox.Width = 120.0;
        startBox.Height = 50.0;
        startBox.Anchor = anchorRange;
        startBox.HasTextFrame = -1;
        startBox.TextFrame = new ExpandoObject();
        startBox.TextFrame.HasText = -1;
        startBox.TextFrame.TextRange = new ExpandoObject();
        startBox.TextFrame.TextRange.Text = "Bắt đầu\r";

        dynamic arrow1 = new ExpandoObject();
        arrow1.Name = "Arrow1";
        arrow1.Type = 1; // AutoShape
        arrow1.AutoShapeType = 33; // RightArrow
        arrow1.HasChart = 0;
        arrow1.HasSmartArt = 0;
        arrow1.Left = 180.0;
        arrow1.Top = 55.0;
        arrow1.Width = 60.0;
        arrow1.Height = 20.0;
        arrow1.Anchor = anchorRange;
        arrow1.HasTextFrame = 0;

        dynamic doc = new ExpandoObject();
        doc.Name = "Flow.docx";
        doc.FullName = @"D:\Flow.docx";
        doc.Path = @"D:\";
        doc.Bookmarks = new FakeThrowingBookmarks();

        dynamic selRange = new ExpandoObject();
        selRange.Text = string.Empty;
        dynamic sel = new ExpandoObject();
        sel.Text = string.Empty;
        sel.Range = selRange;
        sel.InlineShapes = new OneBasedList<object>([]);
        sel.ShapeRange = new OneBasedList<object>([startBox, arrow1]);

        dynamic win = new ExpandoObject();
        win.Document = doc;
        win.Selection = sel;

        var pin = await RunSta(async () =>
        {
            var adapter = new WordAdapter(new ExpandoObject(), new Control(), (object)win);
            return await adapter.CaptureCurrentSelectionAsync();
        });

        Assert.NotNull(pin);
        Assert.Contains("Bắt đầu", pin!.Text);
        Assert.Contains("2 đối tượng", pin.LocationLabel);
        Assert.NotNull(pin.StructuredContent);
        Assert.Contains("StartBox", pin.StructuredContent);
        Assert.Contains("RoundedRectangle", pin.StructuredContent);
        Assert.Contains("Arrow1", pin.StructuredContent);
        Assert.Contains("RightArrow", pin.StructuredContent);
    }

    public sealed class FakeExcelCopyableShapeRange : IEnumerable<object>
    {
        private readonly List<object> _items;
        public FakeExcelCopyableShapeRange(IEnumerable<object> items) => _items = items.ToList();
        public int Count => _items.Count;
        [System.Runtime.CompilerServices.IndexerName("ComElement")]
        public object this[int oneBasedIndex] => _items[oneBasedIndex - 1];
        public object Item(int oneBasedIndex) => _items[oneBasedIndex - 1];
        public void CopyPicture(int appearance, int format) { }
        public IEnumerator<object> GetEnumerator() => _items.GetEnumerator();
        IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
    }

    public sealed class FakeExcelTempChartObject
    {
        public FakeExcelTempChartObject() => Chart = new FakeExcelTempChart();
        public FakeExcelTempChart Chart { get; }
        public void Select() { }
        public void Delete() { }
    }

    public sealed class FakeExcelTempChart
    {
        public void Paste() { }
        public void Export(string path, string filter) =>
            WriteSolidPng(path, 240, 120, Color.FromArgb(34, 197, 94));
    }

    public sealed class FakeExcelChartObjectsCollection
    {
        public int Count => 0;
        public FakeExcelTempChartObject Add(double left, double top, double width, double height) => new();
    }

    public sealed class FakeExcelShapeHostSheet
    {
        public FakeExcelShapeHostSheet(string name, bool protectContents)
        {
            Name = name;
            ProtectContents = protectContents;
        }
        public string Name { get; }
        public bool ProtectContents { get; }
        public object ChartObjects() => new FakeExcelChartObjectsCollection();
    }

    [Fact]
    public async Task Excel_MultiShapeSelection_CapturesCompositeAndGracefullyHandlesProtectedSheet()
    {
        dynamic processBox = new ExpandoObject();
        processBox.Name = "ProcessBox";
        processBox.Type = 1;
        processBox.AutoShapeType = 5;
        processBox.Left = 20.0;
        processBox.Top = 20.0;
        processBox.Width = 140.0;
        processBox.Height = 60.0;
        processBox.HasTextFrame = -1;
        processBox.TextFrame = new ExpandoObject();
        processBox.TextFrame.HasText = -1;
        processBox.TextFrame.TextRange = new ExpandoObject();
        processBox.TextFrame.TextRange.Text = "Xử lý";
        processBox.TopLeftCell = new ExpandoObject();
        processBox.TopLeftCell.Address = new FakeAddressIndexer("B2");
        processBox.BottomRightCell = new ExpandoObject();
        processBox.BottomRightCell.Address = new FakeAddressIndexer("D4");

        dynamic endBox = new ExpandoObject();
        endBox.Name = "EndBox";

        dynamic flowArrow = new ExpandoObject();
        flowArrow.Name = "FlowArrow";
        flowArrow.Type = 9;
        flowArrow.Left = 160.0;
        flowArrow.Top = 50.0;
        flowArrow.Width = 80.0;
        flowArrow.Height = 0.0;
        flowArrow.Connector = -1;
        flowArrow.ConnectorFormat = new ExpandoObject();
        flowArrow.ConnectorFormat.BeginConnected = -1;
        flowArrow.ConnectorFormat.BeginConnectedShape = processBox;
        flowArrow.ConnectorFormat.EndConnected = -1;
        flowArrow.ConnectorFormat.EndConnectedShape = endBox;

        var shapeRange = new FakeExcelCopyableShapeRange([processBox, flowArrow]);

        // Case 1: Protected sheet still captures structured metadata + text without returning null
        var protectedSheet = new FakeExcelShapeHostSheet("ProtectedSheet", protectContents: true);
        dynamic wb = new ExpandoObject();
        wb.Name = "Book1.xlsx";
        wb.FullName = @"D:\Book1.xlsx";
        wb.Path = @"D:\";
        wb.Saved = true;
        wb.ActiveSheet = protectedSheet;

        dynamic sel = new ExpandoObject();
        sel.ShapeRange = shapeRange;

        dynamic app = new ExpandoObject();
        app.ScreenUpdating = true;
        app.EnableEvents = true;
        app.DisplayAlerts = true;

        dynamic win = new ExpandoObject();
        win.Parent = wb;
        win.Selection = sel;

        var protectedPin = await RunSta(async () =>
        {
            var adapter = new ExcelAdapter((object)app, new Control(), (object)win);
            return await adapter.CaptureCurrentSelectionAsync();
        });

        Assert.NotNull(protectedPin);
        Assert.Null(protectedPin!.Images);
        Assert.Contains("Xử lý", protectedPin.Text);
        Assert.NotNull(protectedPin.StructuredContent);
        Assert.Contains("ProcessBox", protectedPin.StructuredContent);
        Assert.Contains("B2:D4", protectedPin.StructuredContent);
        Assert.Contains("connects: ProcessBox -> EndBox", protectedPin.StructuredContent);

        // Case 2: Unprotected sheet captures composite ExcelShapeRange image via CopyPicture + temp chart
        var openSheet = new FakeExcelShapeHostSheet("OpenSheet", protectContents: false);
        wb.ActiveSheet = openSheet;

        var openPin = await RunSta(async () =>
        {
            var adapter = new ExcelAdapter((object)app, new Control(), (object)win);
            return await adapter.CaptureCurrentSelectionAsync();
        });

        Assert.NotNull(openPin);
        Assert.NotNull(openPin!.Images);
        Assert.Single(openPin.Images!);
        Assert.Equal("ExcelShapeRange", openPin.Images![0].SourceKind);
        Assert.Contains("2 đối tượng", openPin.LocationLabel);
    }
}
