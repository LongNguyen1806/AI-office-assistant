using System.Collections;
using System.Dynamic;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using Moq;
using OfficeAiChat.Adapters.Scripting;
using OfficeAiChat.Core.Abstractions;
using OfficeAiChat.Core.Mcp;
using OfficeAiChat.Core.Prompts;
using Xunit;

namespace OfficeAiChat.Core.Tests;

public sealed class Phase1PerformanceAndToolkitTests
{
    public sealed class OneBasedComList<T> : IEnumerable<T>
    {
        private readonly List<T> _items;
        public OneBasedComList(IEnumerable<T> items) => _items = items.ToList();
        public int Count => _items.Count;
        [System.Runtime.CompilerServices.IndexerName("ComElement")]
        public T this[int oneBasedIndex] => _items[oneBasedIndex - 1];
        public T Item(int oneBasedIndex) => _items[oneBasedIndex - 1];

        /// <summary>Word's Paragraphs.First (the walk then follows Paragraph.Next()).</summary>
        public T? First => _items.Count > 0 ? _items[0] : default;
        public void Add(T item) => _items.Add(item);
        public IEnumerator<T> GetEnumerator() => _items.GetEnumerator();
        IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
    }

    // ---------------------------------------------------------------- Roslyn Cache & Warm-up

    [Fact]
    public async Task OfficeScriptRunner_CachesBySha256_SeparatesQueryAndWrite_EvictsLru_AndWarmUpIsSafe()
    {
        OfficeScriptRunner.StartBackgroundWarmUp();
        if (OfficeScriptRunner.WarmUpTaskForTests is { } warmTask)
        {
            await warmTask;
        }

        const string readScript = "var _v = 41001;\nPrint(_v + 2);";
        var (q1, e1) = OfficeScriptRunner.ValidateAndCompile(readScript, readOnlyQuery: true);
        var (q2, e2) = OfficeScriptRunner.ValidateAndCompile(readScript.Replace("\n", "\r\n"), readOnlyQuery: true);
        Assert.NotNull(q1);
        Assert.Null(e1);
        Assert.Null(e2);
        Assert.Same(q1, q2);

        // Same text compiled in write mode MUST produce a distinct cache entry from read-only query mode.
        var (wSame, eSame) = OfficeScriptRunner.ValidateAndCompile(readScript, readOnlyQuery: false);
        Assert.NotNull(wSame);
        Assert.Null(eSame);
        Assert.NotSame(q1, wSame);

        // Mutating script succeeds under write mode, MUST still be rejected under readOnlyQuery: true.
        const string mutatingScript = "doc.Name = \"Changed\";";
        var (wMut, eMutW) = OfficeScriptRunner.ValidateAndCompile(mutatingScript, readOnlyQuery: false);
        Assert.NotNull(wMut);
        Assert.Null(eMutW);

        var (qMut, eMutQ) = OfficeScriptRunner.ValidateAndCompile(mutatingScript, readOnlyQuery: true);
        Assert.Null(qMut);
        Assert.False(string.IsNullOrWhiteSpace(eMutQ));

        // Deterministic LRU eviction test using an isolated capacity-2 cache instance (immune to parallel xUnit tests).
        var lruCache = OfficeScriptRunner.CreateIsolatedCacheForTests(maxEntries: 2);
        var (sA, _) = OfficeScriptRunner.ValidateAndCompileWithCacheForTests("var x = 1;", true, lruCache);
        var (sB, _) = OfficeScriptRunner.ValidateAndCompileWithCacheForTests("var x = 2;", true, lruCache);
        Assert.Equal(2, lruCache.Count);

        // Touch sA so sB becomes least-recently-used; inserting sC must evict sB and keep sA.
        var (sA2, _) = OfficeScriptRunner.ValidateAndCompileWithCacheForTests("var x = 1;", true, lruCache);
        Assert.Same(sA, sA2);
        var (sC, _) = OfficeScriptRunner.ValidateAndCompileWithCacheForTests("var x = 3;", true, lruCache);
        Assert.NotNull(sC);
        Assert.Equal(2, lruCache.Count);

        var (sA3, _) = OfficeScriptRunner.ValidateAndCompileWithCacheForTests("var x = 1;", true, lruCache);
        var (sB2, _) = OfficeScriptRunner.ValidateAndCompileWithCacheForTests("var x = 2;", true, lruCache);
        Assert.Same(sA, sA3);
        Assert.NotSame(sB, sB2);
    }

    // ---------------------------------------------------------------- WordScriptToolkit (`wd`)

    public sealed class FakeWordPageNumbers
    {
        public int? LastAlignment { get; private set; }
        public bool? LastFirstPage { get; private set; }
        public void Add(int alignment, bool firstPage)
        {
            LastAlignment = alignment;
            LastFirstPage = firstPage;
        }
    }

    public sealed class FakeWordHeaderFooter
    {
        public dynamic Range { get; } = CreateTextRange();
        public FakeWordPageNumbers PageNumbers { get; } = new();

        private static dynamic CreateTextRange()
        {
            dynamic r = new ExpandoObject();
            r.Text = string.Empty;
            return r;
        }
    }

    public sealed class FakeWordFind
    {
        private readonly dynamic _ownerRange;
        public FakeWordFind(dynamic ownerRange) => _ownerRange = ownerRange;
        public string? LastFind { get; private set; }
        public string? LastReplace { get; private set; }
        public int ExecuteCount { get; private set; }
        public void ClearFormatting() { }
        public FakeWordFindReplacement Replacement { get; } = new();

        public bool Execute(
            string findText,
            bool matchCase,
            bool matchWholeWord,
            bool matchWildcards,
            bool matchSoundsLike,
            bool matchAllWordForms,
            bool forward,
            int wrap,
            bool format,
            string replaceWith,
            int replaceMode)
        {
            LastFind = findText;
            LastReplace = replaceWith;
            ExecuteCount++;
            string current = Convert.ToString((object?)_ownerRange.Text) ?? string.Empty;
            var comparison = matchCase ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
            if (!current.Contains(findText, comparison))
            {
                return false;
            }

            _ownerRange.Text = current.Replace(findText, replaceWith, comparison);
            return true;
        }
    }

    public sealed class FakeWordFindReplacement
    {
        public void ClearFormatting() { }
    }

    public sealed class FakeWordRange
    {
        public FakeWordRange(string text)
        {
            Text = text;
            Font = new ExpandoObject();
            Font.Name = "Times New Roman";
            Font.Size = 13.0;
            Font.Bold = 0;
            Font.Italic = 0;
            Font.Underline = 0;
            Font.Color = 0;

            ParagraphFormat = new ExpandoObject();
            ParagraphFormat.Alignment = 0;
            ParagraphFormat.LineSpacingRule = 0;
            ParagraphFormat.LineSpacing = 12f;
            ParagraphFormat.SpaceBefore = 0f;
            ParagraphFormat.SpaceAfter = 0f;
            ParagraphFormat.FirstLineIndent = 0f;

            Find = new FakeWordFind(this);
        }

        public string Text { get; set; }
        public object? Style { get; set; }
        public int Start { get; set; }
        public int End => Start + Text.Length;
        public dynamic Font { get; }
        public dynamic ParagraphFormat { get; }
        public FakeWordFind Find { get; }
    }

    public sealed class FakeWordTableCell
    {
        public FakeWordTableCell(string text, int start)
        {
            Range = new FakeWordRange(text) { Start = start };
            Shading = new ExpandoObject();
            Shading.BackgroundPatternColor = 0;
        }
        public FakeWordRange Range { get; }
        public dynamic Shading { get; }
    }

    public sealed class FakeWordTableRow
    {
        public FakeWordTableRow(string text)
        {
            Range = new FakeWordRange(text);
            Shading = new ExpandoObject();
            Shading.BackgroundPatternColor = 0;
        }
        public FakeWordRange Range { get; }
        public dynamic Shading { get; }
        public int HeadingFormat { get; set; }
    }

    public sealed class FakeWordTableObj
    {
        private readonly FakeWordTableCell[,] _cells;
        private readonly (int Row, int Col)? _mergedThrowAt;
        private readonly (int Row, int Col)? _duplicateStartAt;

        public FakeWordTableObj(
            int rowCount,
            int colCount,
            (int Row, int Col)? mergedThrowAt = null,
            (int Row, int Col)? duplicateStartAt = null)
        {
            _mergedThrowAt = mergedThrowAt;
            _duplicateStartAt = duplicateStartAt;
            _cells = new FakeWordTableCell[rowCount, colCount];
            var rows = new List<object>(rowCount);
            for (var r = 0; r < rowCount; r++)
            {
                rows.Add(new FakeWordTableRow(string.Empty));
                for (var c = 0; c < colCount; c++)
                {
                    int start = (r + 1) * 100 + (c + 1);
                    if (_duplicateStartAt.HasValue && _duplicateStartAt.Value == (r + 1, c + 1))
                    {
                        start = (r + 1) * 100 + 1;
                    }

                    _cells[r, c] = new FakeWordTableCell(string.Empty, start);
                }
            }

            Rows = new OneBasedComList<object>(rows);
            Columns = new OneBasedComList<object>(Enumerable.Range(0, colCount).Select(_ => new object()));
            Borders = new ExpandoObject();
            Borders.Enable = 0;
            Range = new FakeWordRange(string.Empty);
            Tables = new OneBasedComList<object>([]);
        }

        public OneBasedComList<object> Rows { get; }
        public OneBasedComList<object> Columns { get; }
        public dynamic Borders { get; }
        public FakeWordRange Range { get; }
        public OneBasedComList<object> Tables { get; }
        public int? LastAutoFitBehavior { get; private set; }

        public void AutoFitBehavior(int behavior) => LastAutoFitBehavior = behavior;

        public FakeWordTableCell Cell(int r, int c)
        {
            if (_mergedThrowAt.HasValue && _mergedThrowAt.Value == (r, c))
            {
                throw new COMException("Merged cell");
            }

            return _cells[r - 1, c - 1];
        }
    }

    public sealed class FakeWordTablesCollection : IEnumerable<object>
    {
        private readonly List<object> _items = [];
        public FakeWordTablesCollection(params FakeWordTableObj[] initial) => _items.AddRange(initial);
        public int Count => _items.Count;
        [System.Runtime.CompilerServices.IndexerName("ComElement")]
        public object this[int idx] => _items[idx - 1];
        public object Item(int idx) => _items[idx - 1];
        public FakeWordTableObj Add(object range, int rows, int cols)
        {
            var tbl = new FakeWordTableObj(rows, cols);
            _items.Add(tbl);
            return tbl;
        }
        public IEnumerator<object> GetEnumerator() => _items.GetEnumerator();
        IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
    }

    public sealed class FakeWordTocEntry
    {
        public bool Updated { get; private set; }
        public void Update() => Updated = true;
    }

    public sealed class FakeWordTocsCollection
    {
        public FakeWordTocEntry? LastAdded { get; private set; }
        public int LastUpper { get; private set; }
        public int LastLower { get; private set; }
        public FakeWordTocEntry Add(
            object range,
            bool useHeadingStyles,
            int upperHeadingLevel,
            int lowerHeadingLevel,
            bool useFields,
            string tableId,
            bool rightAlignPageNumbers,
            bool includePageNumbers,
            string addedStyles,
            bool useHyperlinks,
            bool hidePageNumbersInWeb,
            bool useOutlineLevels)
        {
            LastUpper = upperHeadingLevel;
            LastLower = lowerHeadingLevel;
            LastAdded = new FakeWordTocEntry();
            return LastAdded;
        }
    }

    [Fact]
    public void WordScriptToolkit_SupportsAllReadWriteOperations_AndEnforcesReadOnlyAndFormulaSafety()
    {
        var mergedTable = new FakeWordTableObj(2, 3, mergedThrowAt: (2, 2), duplicateStartAt: (1, 2));
        mergedTable.Cell(1, 1).Range.Text = "Cột 1\r\a";
        mergedTable.Cell(1, 2).Range.Text = "Cột 1\r\a";
        mergedTable.Cell(1, 3).Range.Text = "Cột 3\r\a";
        mergedTable.Cell(2, 1).Range.Text = "A2\r\a";
        mergedTable.Cell(2, 3).Range.Text = "C2\r\a";

        dynamic para1 = new ExpandoObject();
        para1.Next = (Func<object?>)(() => null); // the last paragraph: Word's Paragraph.Next() returns null
        para1.OutlineLevel = 1;
        para1.Range = new FakeWordRange("Tiêu đề 1\r");
        para1.Range.Style = new ExpandoObject();
        para1.Range.Style.NameLocal = "Heading 1";

        dynamic sec1 = new ExpandoObject();
        sec1.PageSetup = new ExpandoObject();
        sec1.PageSetup.Orientation = 0;
        sec1.PageSetup.TopMargin = 56.69f;
        sec1.PageSetup.BottomMargin = 56.69f;
        sec1.PageSetup.LeftMargin = 85.04f;
        sec1.PageSetup.RightMargin = 42.52f;
        sec1.PageSetup.DifferentFirstPageHeaderFooter = 0;
        var hdr1 = new FakeWordHeaderFooter();
        var ftr1 = new FakeWordHeaderFooter();
        sec1.Headers = new OneBasedComList<object>([hdr1]);
        sec1.Footers = new OneBasedComList<object>([ftr1]);

        var contentRange = new FakeWordRange("Xin chào quý khách. Quý khách vui lòng xác nhận.");
        var tables = new FakeWordTablesCollection(mergedTable);
        var tocs = new FakeWordTocsCollection();

        dynamic doc = new ExpandoObject();
        doc.Sections = new OneBasedComList<object>([sec1]);
        doc.Paragraphs = new OneBasedComList<object>([para1]);
        doc.Tables = tables;
        doc.TablesOfContents = tocs;
        doc.Content = contentRange;

        dynamic wordApp = new ExpandoObject();
        wordApp.ActiveDocument = doc;

        object? highlighted = null;
        var wd = new WordScriptToolkit((object)wordApp, (object)doc, obj => highlighted = obj, isReadOnly: false);

        // Read helpers
        Assert.Equal(0x005EC522, wd.HexColor("#22C55E"));
        Assert.Equal(0x000000FF, wd.HexColor("FF0000"));
        var stylesInfo = wd.InspectStyles();
        Assert.Contains("Dọc (Portrait)", stylesInfo);
        Assert.Contains("H1: 1", stylesInfo);

        var tablesInfo = wd.InspectTables();
        Assert.Contains("Bảng #1: 2x3", tablesInfo);
        Assert.Contains("có ô gộp", tablesInfo);

        // ReadTable places cells by their position on the page (merged cells): this fake has no layout, so it is
        // verified against real Word in ToolkitWordScenarios WD03 (--toolkit).

        // Write helpers
        wd.SetPageMarginsCm(2.5, 2.5, 3.0, 2.0, landscape: true);
        Assert.Equal(1, (int)sec1.PageSetup.Orientation);
        Assert.InRange((float)sec1.PageSetup.LeftMargin, 84.9f, 85.2f);

        var targetRange = new FakeWordRange("Nội dung mẫu");
        wd.FormatRange(targetRange, fontName: "Arial", fontSize: 12f, bold: true, colorHex: "#FF0000", alignment: 1, lineSpacingMultiple: 1.5f, firstLineIndentCm: 1.0f);
        Assert.Equal("Arial", (string)targetRange.Font.Name);
        Assert.Equal(-1, (int)targetRange.Font.Bold);
        Assert.Equal(0x000000FF, (int)targetRange.Font.Color);
        Assert.Equal(18f, (float)targetRange.ParagraphFormat.LineSpacing);
        Assert.Same(targetRange, highlighted);

        wd.ApplyHeading(targetRange, 2, "Mục II");
        Assert.Equal("Mục II", targetRange.Text);
        Assert.Equal(-3, (int)targetRange.Style!);

        // CreateStyledTable (placement next to existing text) and ReplaceAll (per-match replace, long text, ^)
        // depend on real Word range behaviour that this fake cannot model: they are covered by the real-Word
        // scenarios W11/W12 (tests/OfficeAiChat.RealOfficeTests). Table styling itself is checked here.
        var createdTbl = tables.Add(targetRange, 4, 2);
        wd.StyleTable(createdTbl, fontName: "Segoe UI", fontSize: 11f);
        Assert.Equal(4, createdTbl.Rows.Count);
        Assert.Equal(-1, ((FakeWordTableRow)createdTbl.Rows[1]).HeadingFormat);
        Assert.Equal(2, createdTbl.LastAutoFitBehavior);
        _ = contentRange;

        // Page numbers are a PAGE field added to the footer story (real Word: ToolkitWordScenarios WD11).
        wd.SetHeaderFooter("CÔNG TY ABC", "Tài liệu nội bộ", addPageNumbers: false, differentFirstPage: true);
        Assert.Equal("CÔNG TY ABC", (string)hdr1.Range.Text);
        Assert.Equal("Tài liệu nội bộ", (string)ftr1.Range.Text);

        wd.InsertToc(targetRange, 1, 3, true);
        Assert.NotNull(tocs.LastAdded);
        Assert.True(tocs.LastAdded!.Updated);
        Assert.Equal(1, tocs.LastUpper);
        Assert.Equal(3, tocs.LastLower);

        // Word text is never evaluated: a document that names WEBSERVICE/INCLUDETEXT (an SRS, a security guide) is
        // written verbatim, not refused or silently altered.
        // (ReplaceAll needs real Word ranges: covered by the real-Office toolkit scenarios.)
        wd.ApplyHeading(targetRange, 1, "=WEBSERVICE(\"http://evil\")");
        wd.SetHeaderFooter("INCLUDETEXT \"http://evil\"");

        // Read-only mode blocks all 8 write methods while keeping read methods working
        var wdRo = new WordScriptToolkit((object)wordApp, (object)doc, isReadOnly: true);
        Assert.Contains("Tổng số bảng", wdRo.InspectTables());
        Assert.Equal(0x000000FF, wdRo.HexColor("#FF0000"));
        Assert.Throws<InvalidOperationException>(() => wdRo.SetPageMarginsCm());
        Assert.Throws<InvalidOperationException>(() => wdRo.FormatRange(targetRange, bold: true));
        Assert.Throws<InvalidOperationException>(() => wdRo.ApplyHeading(targetRange, 1));
        Assert.Throws<InvalidOperationException>(() => wdRo.CreateStyledTable(targetRange, ["A"], [["1"]]));
        Assert.Throws<InvalidOperationException>(() => wdRo.StyleTable(mergedTable));
        Assert.Throws<InvalidOperationException>(() => wdRo.ReplaceAll("a", "b"));
        Assert.Throws<InvalidOperationException>(() => wdRo.SetHeaderFooter("h"));
        Assert.Throws<InvalidOperationException>(() => wdRo.InsertToc(targetRange));
    }

    // ---------------------------------------------------------------- PowerPointScriptToolkit (`ppt`)

    public sealed class FakePptShape
    {
        public FakePptShape(string name, int type, double left, double top, double width, double height, string? text = null)
        {
            Name = name;
            Type = type;
            Left = (float)left;
            Top = (float)top;
            Width = (float)width;
            Height = (float)height;
            Fill = new FakePptFill();
            Line = new FakePptLine();
            TextFrame = new FakePptTextFrame(text ?? string.Empty);
            HasTextFrame = -1;
            PlaceholderFormat = new ExpandoObject();
            PlaceholderFormat.Type = 0;
            GroupItems = new OneBasedComList<object>([]);
        }

        public string Name { get; set; }
        public int Type { get; }
        public float Left { get; set; }
        public float Top { get; set; }
        public float Width { get; set; }
        public float Height { get; set; }
        public int HasTextFrame { get; set; }
        public int HasTable { get; set; }
        public FakePptFill Fill { get; }
        public FakePptLine Line { get; }
        public FakePptTextFrame TextFrame { get; }
        public dynamic PlaceholderFormat { get; }
        public OneBasedComList<object> GroupItems { get; set; }
        public FakePptTable? Table { get; set; }
    }

    public sealed class FakePptFill
    {
        public int Visible { get; set; }
        public bool SolidCalled { get; private set; }
        public dynamic ForeColor { get; } = CreateColor();
        public void Solid() => SolidCalled = true;

        private static dynamic CreateColor()
        {
            dynamic c = new ExpandoObject();
            c.RGB = 0;
            return c;
        }
    }

    public sealed class FakePptLine
    {
        public int Visible { get; set; }
        public float Weight { get; set; }
        public dynamic ForeColor { get; } = CreateColor();

        private static dynamic CreateColor()
        {
            dynamic c = new ExpandoObject();
            c.RGB = 0;
            return c;
        }
    }

    public sealed class FakePptTextFrame
    {
        public FakePptTextFrame(string initial) => TextRange = new FakePptTextRange(initial);
        public int HasText => string.IsNullOrEmpty(TextRange.Text) ? 0 : -1;
        public int WordWrap { get; set; }
        public FakePptTextRange TextRange { get; }
    }

    public sealed class FakePptTextRange
    {
        public FakePptTextRange(string text)
        {
            Text = text;
            Font = new ExpandoObject();
            Font.Name = "Calibri";
            Font.Size = 11f;
            Font.Bold = 0;
            Font.Color = new ExpandoObject();
            Font.Color.RGB = 0;
            ParagraphFormat = new ExpandoObject();
            ParagraphFormat.Alignment = 1;
        }

        public string Text { get; set; }
        public dynamic Font { get; }
        public dynamic ParagraphFormat { get; }
    }

    public sealed class FakePptTable
    {
        private readonly FakePptTableCell[,] _cells;
        public FakePptTable(int rows, int cols)
        {
            Rows = new OneBasedComList<object>(Enumerable.Range(0, rows).Select(_ => new object()));
            Columns = new OneBasedComList<object>(Enumerable.Range(0, cols).Select(_ => new object()));
            _cells = new FakePptTableCell[rows, cols];
            for (var r = 0; r < rows; r++)
            {
                for (var c = 0; c < cols; c++)
                {
                    _cells[r, c] = new FakePptTableCell($"cell_{r}_{c}");
                }
            }
        }
        public OneBasedComList<object> Rows { get; }
        public OneBasedComList<object> Columns { get; }
        public FakePptTableCell Cell(int r, int c) => _cells[r - 1, c - 1];
    }

    public sealed class FakePptTableCell
    {
        public FakePptTableCell(string name) => Shape = new FakePptShape(name, 19, 0, 0, 100, 30);
        public FakePptShape Shape { get; }
    }

    public sealed class FakePptShapesCollection : IEnumerable<object>
    {
        private readonly List<object> _items = [];
        private int _seq;
        public FakePptShapesCollection(params FakePptShape[] initial) => _items.AddRange(initial);
        public int Count => _items.Count;
        public int HasTitle { get; set; }
        public FakePptShape? Title { get; set; }
        [System.Runtime.CompilerServices.IndexerName("ComElement")]
        public object this[int idx] => _items[idx - 1];
        public object Item(int idx) => _items[idx - 1];
        [System.Runtime.CompilerServices.IndexerName("ComElement")]
        public object this[string name] => _items.First(s => string.Equals(((FakePptShape)s).Name, name, StringComparison.OrdinalIgnoreCase));

        public FakePptShape AddTextbox(int orientation, float left, float top, float width, float height)
        {
            var shp = new FakePptShape($"TextBox_{++_seq}", 17, left, top, width, height);
            _items.Add(shp);
            return shp;
        }

        public FakePptShape AddShape(int autoShapeType, float left, float top, float width, float height)
        {
            var shp = new FakePptShape($"Shape_{++_seq}", 1, left, top, width, height);
            _items.Add(shp);
            return shp;
        }

        public FakePptShape AddTable(int rows, int cols, float left, float top, float width, float height)
        {
            var shp = new FakePptShape($"Table_{++_seq}", 19, left, top, width, height)
            {
                HasTextFrame = 0,
                HasTable = -1,
                Table = new FakePptTable(rows, cols)
            };
            _items.Add(shp);
            return shp;
        }

        public IEnumerator<object> GetEnumerator() => _items.GetEnumerator();
        IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
    }

    public sealed class FakePptSlideObj
    {
        private readonly FakePptSlidesCollection _owner;
        public FakePptSlideObj(FakePptSlidesCollection owner, int index, FakePptShapesCollection shapes)
        {
            _owner = owner;
            SlideIndex = index;
            Shapes = shapes;
            SlideShowTransition = new ExpandoObject();
            SlideShowTransition.Hidden = 0;
            Background = new ExpandoObject();
            Background.Fill = new FakePptFill();
            NotesPage = new ExpandoObject();
            var notesBody = new FakePptShape("NotesBody", 14, 0, 0, 400, 200);
            notesBody.PlaceholderFormat.Type = 2;
            NotesPage.Shapes = new OneBasedComList<object>([notesBody]);
        }

        public int SlideIndex { get; set; }
        public int FollowMasterBackground { get; set; } = -1;
        public FakePptShapesCollection Shapes { get; }
        public dynamic SlideShowTransition { get; }
        public dynamic Background { get; }
        public dynamic NotesPage { get; }

        public OneBasedComList<object> Duplicate()
        {
            var copy = new FakePptSlideObj(_owner, _owner.Count + 1, new FakePptShapesCollection());
            _owner.InsertSlide(copy);
            return new OneBasedComList<object>([copy]);
        }
    }

    public sealed class FakePptSlidesCollection : IEnumerable<object>
    {
        private readonly List<FakePptSlideObj> _slides = [];
        public int Count => _slides.Count;
        [System.Runtime.CompilerServices.IndexerName("ComElement")]
        public FakePptSlideObj this[int index] => _slides[index - 1];
        public FakePptSlideObj Item(int index) => _slides[index - 1];

        public void InsertSlide(FakePptSlideObj s) => _slides.Add(s);

        public FakePptSlideObj Add(int index, int layout)
        {
            var titleShape = new FakePptShape("Title 1", 14, 40, 20, 800, 60);
            var shapes = new FakePptShapesCollection(titleShape) { HasTitle = -1, Title = titleShape };
            var slide = new FakePptSlideObj(this, index, shapes);
            _slides.Insert(index - 1, slide);
            for (var i = 0; i < _slides.Count; i++) _slides[i].SlideIndex = i + 1;
            return slide;
        }

        public IEnumerator<object> GetEnumerator() => _slides.Cast<object>().GetEnumerator();
        IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
    }

    [Fact]
    public void PowerPointScriptToolkit_SupportsAllReadWriteOperations_AndEnforcesReadOnlyAndFormulaSafety()
    {
        var slides = new FakePptSlidesCollection();
        var boxA = new FakePptShape("BoxA", 1, 50, 100, 160, 80, "Nội dung A");
        var boxOverlap = new FakePptShape("BoxOverlap", 1, 120, 120, 160, 80, "Nội dung đè");
        var boxOutOfBounds = new FakePptShape("OffSlide", 1, 900, 100, 120, 60, "Tràn mép");
        var groupChild = new FakePptShape("GroupChild", 17, 50, 220, 100, 40, "Chữ trong nhóm");
        var groupShape = new FakePptShape("Group1", 6, 50, 220, 100, 40) { HasTextFrame = 0, GroupItems = new OneBasedComList<object>([groupChild]) };

        var slide1 = new FakePptSlideObj(slides, 1, new FakePptShapesCollection(boxA, boxOverlap, boxOutOfBounds, groupShape));
        slides.InsertSlide(slide1);

        dynamic pres = new ExpandoObject();
        pres.Slides = slides;
        pres.PageSetup = new ExpandoObject();
        pres.PageSetup.SlideWidth = 960.0;
        pres.PageSetup.SlideHeight = 540.0;

        dynamic view = new ExpandoObject();
        view.Slide = slide1;
        dynamic activeWin = new ExpandoObject();
        activeWin.View = view;

        dynamic pptApp = new ExpandoObject();
        pptApp.ActivePresentation = pres;
        pptApp.ActiveWindow = activeWin;

        var ppt = new PowerPointScriptToolkit((object)pptApp, (object)pres, (object)activeWin, isReadOnly: false);

        // Read helpers
        Assert.Equal(0x002A170F, ppt.HexColor("#0F172A"));
        var layoutInfo = ppt.InspectSlideLayout(slide1);
        Assert.Contains("OUT_OF_BOUNDS", layoutInfo);
        Assert.Contains("OVERLAP", layoutInfo);
        var outline = ppt.InspectDeckOutline();
        Assert.Contains("Slide 1", outline);

        // Write helpers
        var slide2 = (FakePptSlideObj)ppt.AddSlide(null, 12, "Slide Mới");
        Assert.Equal(2, slides.Count);
        Assert.Equal("Slide Mới", slide2.Shapes.Title!.TextFrame.TextRange.Text);

        var slide3 = (FakePptSlideObj)ppt.DuplicateSlide(1);
        Assert.Equal(3, slides.Count);
        Assert.NotSame(slide1, slide3);

        ppt.SetSlideBackground(slide2, "#0F172A");
        Assert.Equal(0, slide2.FollowMasterBackground);
        Assert.Equal(0x002A170F, (int)slide2.Background.Fill.ForeColor.RGB);

        var tb = (FakePptShape)ppt.AddTextBox(slide2, 40, 40, 300, 50, "Tiêu đề TB", "Segoe UI", 24f, true, "#FFFFFF", 2, true);
        Assert.Equal("Tiêu đề TB", tb.TextFrame.TextRange.Text);
        Assert.Equal(2, (int)tb.TextFrame.TextRange.ParagraphFormat.Alignment);

        var card1 = (FakePptShape)ppt.AddStyledShape(slide2, 5, 50, 120, 200, 90, "#22C55E", "none", null, "Card 1", "Segoe UI", 14f, true, "#FFFFFF");
        var card2 = (FakePptShape)ppt.AddStyledShape(slide2, 5, 300, 160, 120, 70, "#3B82F6", "#1E40AF", 2f, "Card 2");
        var card3 = (FakePptShape)ppt.AddStyledShape(slide2, 5, 500, 180, 140, 80, "#F59E0B");
        Assert.Equal(0, card1.Line.Visible);
        Assert.Equal(-1, card1.Fill.Visible);
        Assert.Equal(2f, card2.Line.Weight);

        var tblShape = (FakePptShape)ppt.AddStyledTable(slide2, 60, 260, 600, 180, ["Hạng mục", "Giá trị"], [["A", "10"], ["B", "20"]]);
        Assert.Equal(-1, tblShape.HasTable);
        Assert.Equal("Hạng mục", tblShape.Table!.Cell(1, 1).Shape.TextFrame.TextRange.Text);
        Assert.Equal("20", tblShape.Table.Cell(3, 2).Shape.TextFrame.TextRange.Text);

        ppt.AlignShapes(slide2, [card1.Name, card2.Name, card3.Name], "top");
        Assert.Equal(120f, card2.Top);
        Assert.Equal(120f, card3.Top);

        ppt.AlignShapes(slide2, [card1.Name, card2.Name], "same_width");
        Assert.Equal(200f, card2.Width);

        ppt.DistributeShapes(slide2, [card1.Name, card2.Name, card3.Name], horizontal: true, gapPt: 20);
        Assert.Equal(card1.Left + card1.Width + 20f, card2.Left);
        Assert.Equal(card2.Left + card2.Width + 20f, card3.Left);

        ppt.AlignShapes(slide2, [card1.Name], "center_on_slide");
        Assert.InRange(card1.Left + card1.Width / 2.0, 479.5, 480.5);
        Assert.InRange(card1.Top + card1.Height / 2.0, 269.5, 270.5);

        int restyledCount = ppt.RestyleDeckFonts("Segoe UI", minFontSize: 16f, textColorHex: "#111111");
        Assert.True(restyledCount >= 5);
        Assert.Equal("Segoe UI", (string)groupChild.TextFrame.TextRange.Font.Name);
        Assert.Equal(16f, (float)groupChild.TextFrame.TextRange.Font.Size);
        Assert.Equal("Segoe UI", (string)tblShape.Table.Cell(3, 2).Shape.TextFrame.TextRange.Font.Name);

        ppt.SetNotes(slide2, "Ghi chú Slide 2");
        var notesShape = (FakePptShape)slide2.NotesPage.Shapes[1];
        Assert.Equal("Ghi chú Slide 2", notesShape.TextFrame.TextRange.Text);

        // PowerPoint has no formulas or fields: such text is just text and is written verbatim
        ppt.AddTextBox(slide2, 0, 0, 100, 30, "=WEBSERVICE(\"http://evil\")");
        ppt.SetNotes(slide2, "=cmd|' /C calc'!A0");
        Assert.Equal("=cmd|' /C calc'!A0", ((FakePptShape)slide2.NotesPage.Shapes[1]).TextFrame.TextRange.Text);

        // Read-only mode blocks all 10 write methods while keeping read methods working
        var pptRo = new PowerPointScriptToolkit((object)pptApp, (object)pres, (object)activeWin, isReadOnly: true);
        Assert.Contains("Slide 1", pptRo.InspectSlideLayout(slide1));
        Assert.Throws<InvalidOperationException>(() => pptRo.AddSlide());
        Assert.Throws<InvalidOperationException>(() => pptRo.DuplicateSlide(1));
        Assert.Throws<InvalidOperationException>(() => pptRo.SetSlideBackground(slide1, "#FFFFFF"));
        Assert.Throws<InvalidOperationException>(() => pptRo.AddTextBox(slide1, 0, 0, 100, 50, "hi"));
        Assert.Throws<InvalidOperationException>(() => pptRo.AddStyledShape(slide1, 1, 0, 0, 100, 50));
        Assert.Throws<InvalidOperationException>(() => pptRo.AddStyledTable(slide1, 0, 0, 200, 100, ["A"], [["1"]]));
        Assert.Throws<InvalidOperationException>(() => pptRo.AlignShapes(slide1, ["BoxA", "BoxOverlap"], "top"));
        Assert.Throws<InvalidOperationException>(() => pptRo.DistributeShapes(slide1, ["BoxA", "BoxOverlap"]));
        Assert.Throws<InvalidOperationException>(() => pptRo.RestyleDeckFonts("Arial"));
        Assert.Throws<InvalidOperationException>(() => pptRo.SetNotes(slide1, "note"));
    }

    // ---------------------------------------------------------------- Reflection Contract & Skills

    [Fact]
    public void WordAndPowerPointToolkitReferences_ListEveryPublicMethod_AndShipCorrectSkillsUnder24KB()
    {
        var wordMethods = typeof(WordScriptToolkit)
            .GetMethods(BindingFlags.Public | BindingFlags.Instance | BindingFlags.DeclaredOnly)
            .Where(m => !m.IsSpecialName)
            .Select(m => m.Name)
            .Distinct()
            .ToList();
        Assert.Equal(15, wordMethods.Count); // + Outline, ReadText (large documents, read in parts)
        foreach (var name in wordMethods)
        {
            Assert.Contains("wd." + name + "(", PromptBuilder.WordToolkitReference);
        }

        var pptMethods = typeof(PowerPointScriptToolkit)
            .GetMethods(BindingFlags.Public | BindingFlags.Instance | BindingFlags.DeclaredOnly)
            .Where(m => !m.IsSpecialName)
            .Select(m => m.Name)
            .Distinct()
            .ToList();
        Assert.Equal(13, pptMethods.Count);
        foreach (var name in pptMethods)
        {
            Assert.Contains("ppt." + name + "(", PromptBuilder.PowerPointToolkitReference);
        }

        var wordFiles = PromptBuilder.BuildWorkspaceFiles(OfficeAppType.Word, toolMode: true);
        Assert.True(wordFiles.ContainsKey($".agents/skills/{PromptBuilder.WordAdvancedSkillName}/SKILL.md"));
        Assert.False(wordFiles.ContainsKey($".agents/skills/{PromptBuilder.ExcelAdvancedSkillName}/SKILL.md"));
        Assert.False(wordFiles.ContainsKey($".agents/skills/{PromptBuilder.PowerPointAdvancedSkillName}/SKILL.md"));

        var pptFiles = PromptBuilder.BuildWorkspaceFiles(OfficeAppType.PowerPoint, toolMode: true);
        Assert.True(pptFiles.ContainsKey($".agents/skills/{PromptBuilder.PowerPointAdvancedSkillName}/SKILL.md"));
        Assert.False(pptFiles.ContainsKey($".agents/skills/{PromptBuilder.ExcelAdvancedSkillName}/SKILL.md"));
        Assert.False(pptFiles.ContainsKey($".agents/skills/{PromptBuilder.WordAdvancedSkillName}/SKILL.md"));

        foreach (var app in new[] { OfficeAppType.Word, OfficeAppType.Excel, OfficeAppType.PowerPoint })
        {
            foreach (var toolMode in new[] { false, true })
            {
                foreach (var kv in PromptBuilder.BuildWorkspaceFiles(app, toolMode))
                {
                    Assert.True(Encoding.UTF8.GetByteCount(kv.Value) < 24_000, $"{app} toolMode={toolMode} {kv.Key} exceeded 24KB");
                }
            }
        }

        var wordAdapterMock = new Mock<IOfficeAdapter>();
        wordAdapterMock.SetupGet(a => a.AppType).Returns(OfficeAppType.Word);
        var wordTools = new OfficeMcpTools(wordAdapterMock.Object).Tools;
        Assert.Contains("wd.CreateStyledTable(", wordTools.Single(t => t.Name == "office_run_script").Description);
        Assert.Contains("wd.InspectStyles(", wordTools.Single(t => t.Name == "office_query").Description);

        var pptAdapterMock = new Mock<IOfficeAdapter>();
        pptAdapterMock.SetupGet(a => a.AppType).Returns(OfficeAppType.PowerPoint);
        var pptTools = new OfficeMcpTools(pptAdapterMock.Object).Tools;
        Assert.Contains("ppt.AlignShapes(", pptTools.Single(t => t.Name == "office_run_script").Description);
        Assert.Contains("ppt.InspectSlideLayout(", pptTools.Single(t => t.Name == "office_query").Description);
    }
}
