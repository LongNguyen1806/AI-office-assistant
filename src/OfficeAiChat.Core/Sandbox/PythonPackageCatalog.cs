using System.Text;
using System.Text.RegularExpressions;

namespace OfficeAiChat.Core.Sandbox;

/// <summary>
/// What each Python library shipped with the add-in is for, shown to the agent in office_run_python so it imports
/// what exists instead of guessing (a guessed <c>import pypdf</c> cost two tool steps before this). Only libraries
/// listed in the runtime's own manifest (officeai-packages.json, written by installer\fetch-python.ps1) are shown;
/// a unit test keeps this catalog in sync with the package list of fetch-python.ps1.
/// </summary>
public static class PythonPackageCatalog
{
    /// <param name="Import">Top-level import name.</param>
    /// <param name="Distribution">pip name, as in fetch-python.ps1.</param>
    public sealed record Entry(string Group, string Import, string Distribution, string Purpose);

    public static readonly IReadOnlyList<Entry> Entries =
    [
        new("Bảng & số liệu", "pandas", "pandas", ""),
        new("Bảng & số liệu", "numpy", "numpy", ""),
        new("Bảng & số liệu", "polars", "polars", "bảng lớn, nhanh hơn pandas"),
        new("Bảng & số liệu", "duckdb", "duckdb", "SQL thẳng trên csv/xlsx/parquet/DataFrame"),
        new("Bảng & số liệu", "pyarrow", "pyarrow", "parquet/arrow"),
        new("Bảng & số liệu", "python_calamine", "python-calamine", "đọc xlsx/xls rất nhanh; pandas.read_excel(engine=\"calamine\")"),
        new("Thống kê", "scipy", "scipy", ""),
        new("Thống kê", "statsmodels", "statsmodels", "hồi quy, chuỗi thời gian"),
        new("Thống kê", "sklearn", "scikit-learn", "phân cụm, dự báo"),
        new("Biểu đồ (ảnh PNG)", "matplotlib", "matplotlib", "dùng matplotlib.use(\"Agg\")"),
        new("Biểu đồ (ảnh PNG)", "seaborn", "seaborn", ""),
        new("PDF", "pdfplumber", "pdfplumber", "đọc chữ + bảng: page.extract_text()/extract_tables(), ưu tiên cho PDF"),
        new("PDF", "pypdfium2", "pypdfium2", "chuyển trang PDF thành ảnh"),
        new("PDF", "pypdf", "pypdf", "ghép/tách/xoay/đặt mật khẩu"),
        new("PDF", "reportlab", "reportlab", "tạo PDF"),
        new("File Office trên đĩa", "openpyxl", "openpyxl", "xlsx đọc/ghi, giữ định dạng"),
        new("File Office trên đĩa", "xlsxwriter", "xlsxwriter", "ghi xlsx mới, nhanh"),
        new("File Office trên đĩa", "xlrd", "xlrd", "đọc .xls cũ"),
        new("File Office trên đĩa", "docx", "python-docx", "import docx"),
        new("File Office trên đĩa", "docxtpl", "docxtpl", "điền dữ liệu vào mẫu Word {{ }}"),
        new("File Office trên đĩa", "pptx", "python-pptx", "import pptx"),
        new("Văn bản & ảnh", "PIL", "pillow", "import PIL"),
        new("Văn bản & ảnh", "lxml", "lxml", ""),
        new("Văn bản & ảnh", "bs4", "beautifulsoup4", "đọc HTML"),
        new("Văn bản & ảnh", "markdown", "markdown", ""),
        new("Văn bản & ảnh", "jinja2", "jinja2", ""),
        new("Văn bản & ảnh", "tabulate", "tabulate", "cần cho DataFrame.to_markdown()"),
        new("Văn bản & ảnh", "rapidfuzz", "rapidfuzz", "so khớp tên gần đúng"),
        new("Văn bản & ảnh", "charset_normalizer", "charset-normalizer", "đoán bảng mã file csv/txt"),
        new("Văn bản & ảnh", "unidecode", "unidecode", "bỏ dấu tiếng Việt"),
        new("Văn bản & ảnh", "num2words", "num2words", "đọc số thành chữ: num2words(1250000, lang=\"vi_VN\")"),
        new("Văn bản & ảnh", "qrcode", "qrcode", ""),
        new("Văn bản & ảnh", "barcode", "python-barcode", "import barcode"),
    ];

    /// <summary>Imports agents reach for that are not shipped, with what to use instead.</summary>
    private static readonly Dictionary<string, string> Alternatives = new(StringComparer.OrdinalIgnoreCase)
    {
        ["fitz"] = "pdfplumber (chữ, bảng) hoặc pypdfium2 (trang → ảnh)",
        ["pymupdf"] = "pdfplumber (chữ, bảng) hoặc pypdfium2 (trang → ảnh)",
        ["PyPDF2"] = "pypdf (tên mới của PyPDF2), hoặc pdfplumber để đọc chữ/bảng",
        ["pdf2image"] = "pypdfium2: pypdfium2.PdfDocument(path)[i].render(scale=2).to_pil()",
        ["tabula"] = "pdfplumber: page.extract_tables()",
        ["camelot"] = "pdfplumber: page.extract_tables()",
        ["pdfminer"] = "pdfplumber",
        ["docx2txt"] = "python-docx (import docx)",
        ["cv2"] = "PIL (Pillow) cho xử lý ảnh cơ bản",
        ["pytesseract"] = "chưa có OCR trong sandbox; PDF có chữ thì đọc bằng pdfplumber",
        ["easyocr"] = "chưa có OCR trong sandbox; PDF có chữ thì đọc bằng pdfplumber",
        ["xlwings"] = "sandbox không điều khiển Office: sửa tài liệu bằng office_run_script; đọc file xlsx bằng openpyxl/pandas",
        ["win32com"] = "sandbox không điều khiển Office: dùng office_run_script",
        ["pythoncom"] = "sandbox không điều khiển Office: dùng office_run_script",
        ["requests"] = "urllib.request (thư viện chuẩn), chỉ chạy khi người dùng bật mạng cho sandbox",
        ["plotly"] = "matplotlib / seaborn (xuất PNG)",
    };

    private static readonly Regex MissingModule = new(@"No module named '([^'.]+)", RegexOptions.CultureInvariant);

    /// <summary>
    /// Text for the office_run_python description. <paramref name="installedImports"/> is null when the runtime has no
    /// manifest (the user's own Python): then the agent is told to check with find_spec before importing.
    /// </summary>
    public static string Describe(IReadOnlyCollection<string>? installedImports)
    {
        if (installedImports is null)
        {
            return " Python của máy người dùng: chưa rõ thư viện nào đã cài, kiểm tra bằng importlib.util.find_spec(\"tên\") trước khi import.";
        }

        var installed = new HashSet<string>(installedImports, StringComparer.OrdinalIgnoreCase);
        var sb = new StringBuilder(" Thư viện có sẵn (không cài thêm được; chỉ import các gói này và thư viện chuẩn): ");
        foreach (var group in Entries.Where(e => installed.Contains(e.Import)).GroupBy(e => e.Group))
        {
            sb.Append(group.Key).Append(": ");
            sb.Append(string.Join(", ", group.Select(e => e.Purpose.Length == 0 ? e.Import : $"{e.Import} ({e.Purpose})")));
            sb.Append("; ");
        }

        sb.Append("KHÔNG có: PyMuPDF/fitz, opencv, OCR, torch, plotly.");
        return sb.ToString();
    }

    /// <summary>
    /// A hint appended to a failed run that hit ModuleNotFoundError: what to use instead and what is installed,
    /// so the next attempt is right without a step spent listing modules. Null when the error is something else.
    /// </summary>
    public static string? HintForError(string? stderr, IReadOnlyCollection<string>? installedImports)
    {
        if (string.IsNullOrEmpty(stderr))
        {
            return null;
        }

        var match = MissingModule.Match(stderr);
        if (!match.Success)
        {
            return null;
        }

        var module = match.Groups[1].Value;
        var sb = new StringBuilder($"Gợi ý: sandbox không có module '{module}' và không cài thêm được.");
        if (Alternatives.TryGetValue(module, out var alternative))
        {
            sb.Append(" Dùng thay: ").Append(alternative).Append('.');
        }

        if (installedImports is not null)
        {
            var installed = new HashSet<string>(installedImports, StringComparer.OrdinalIgnoreCase);
            sb.Append(" Có sẵn: ").Append(string.Join(", ", Entries.Where(e => installed.Contains(e.Import)).Select(e => e.Import))).Append('.');
        }

        return sb.ToString();
    }
}
