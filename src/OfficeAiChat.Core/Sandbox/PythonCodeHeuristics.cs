using System.Text.RegularExpressions;

namespace OfficeAiChat.Core.Sandbox;

/// <summary>
/// Spots Python that writes a data file built from values typed into the code instead of read from a source file
/// (seen in a real run: the agent retyped a PDF's tables as literals, 35k output tokens, nothing reusable).
/// </summary>
public static partial class PythonCodeHeuristics
{
    /// <summary>String literals needed before the code counts as holding a typed-in table.</summary>
    private const int MinStringLiterals = 25;

    [GeneratedRegex(@"LINKED_DIR|LINKED_PATHS|pdfplumber\.open|PdfDocument\(|PdfReader\(|\bread_(csv|excel|json|parquet|table)\(|load_workbook\(|Document\(|Presentation\(|\bopen\(\s*[^,()]+\)|\bopen\([^)]*['""]r['""]|listdir\(|glob\(")]
    private static partial Regex ReadsInput();

    [GeneratedRegex(@"json\.dump|\.to_(csv|json|excel|parquet)\(|csv\.writer|writerows?\(")]
    private static partial Regex WritesData();

    [GeneratedRegex(@"""[^""\r\n]+""|'[^'\r\n]+'")]
    private static partial Regex StringLiteral();

    public const string TypedDataHint =
        "Gợi ý: code này KHÔNG đọc file nguồn nào mà ghi ra bảng số liệu gõ tay trong code. Hãy trích bằng code từ file nguồn " +
        "(vd pdfplumber: page.extract_tables()/extract_text(), pandas.read_excel/read_csv) rồi chuẩn hóa bằng code; " +
        "cột suy luận thêm phải tính bằng code. Số liệu gõ tay tốn token, dễ sai và không lưu được thành công cụ.";

    public static bool LooksLikeTypedData(string? code) =>
        !string.IsNullOrEmpty(code) &&
        WritesData().IsMatch(code) &&
        !ReadsInput().IsMatch(code) &&
        StringLiteral().Count(code) >= MinStringLiterals;
}
