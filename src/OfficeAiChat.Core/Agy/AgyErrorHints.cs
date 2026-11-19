namespace OfficeAiChat.Core.Agy;

/// <summary>
/// Turns raw agy CLI errors into an actionable Vietnamese hint for the chat UI.
/// The original message is kept so the user (or support) can still see the real cause.
/// </summary>
public static class AgyErrorHints
{
    public static string Explain(string? rawError)
    {
        var raw = (rawError ?? string.Empty).Trim();
        var hint = GetHint(raw);
        return hint is null ? raw : $"{hint}\n\nChi tiết: {raw}";
    }

    private static string? GetHint(string raw)
    {
        if (Contains(raw, "no such host") || Contains(raw, "dial tcp") || Contains(raw, "network is unreachable") ||
            Contains(raw, "i/o timeout") || Contains(raw, "connection refused"))
        {
            return "Không kết nối được tới máy chủ của agy (mất mạng hoặc lỗi DNS/proxy). Kiểm tra kết nối Internet rồi thử lại.";
        }

        if (Contains(raw, "No capacity") || (Contains(raw, "UNAVAILABLE") && Contains(raw, "503")))
        {
            return "⛔ Máy chủ Gemini đang quá tải model này (lỗi 503 phía máy chủ, không phải do hết hạn mức tài khoản). " +
                   "agy đã tự thử lại nhưng máy chủ vẫn không phản hồi, nên đã dừng yêu cầu; chưa có gì được ghi vào tài liệu. " +
                   "Phiên chat vẫn giữ nguyên — đợi vài phút rồi gửi lại yêu cầu.";
        }

        if (Contains(raw, "not recognized as a known model") || Contains(raw, "invalid model selection"))
        {
            return "agy không tải được danh sách model, nên chưa nhận ra model đang chọn. " +
                   "Thường do vừa mất kết nối Internet hoặc phiên đăng nhập agy hết hạn. " +
                   "Kiểm tra mạng (hoặc mở terminal chạy `agy` để đăng nhập lại) rồi gửi lại; nếu vẫn lỗi, chọn model khác trong ⚙ Cài đặt.";
        }

        if (Contains(raw, "not logged into") || Contains(raw, "not logged in") || Contains(raw, "unauthenticated") ||
            Contains(raw, "token source"))
        {
            return "agy chưa đăng nhập hoặc phiên đăng nhập đã hết hạn. Mở terminal, chạy `agy` để đăng nhập, rồi thử lại.";
        }

        if (Contains(raw, "empty conversation id"))
        {
            return "Máy chủ agy tạm thời không tạo được phiên hội thoại. Vui lòng thử lại sau ít phút.";
        }

        if (Contains(raw, "filename or extension is too long"))
        {
            return "Không khởi chạy được agy vì đường dẫn/tham số quá dài. Hãy rút ngắn đường dẫn thư mục liên kết rồi thử lại.";
        }

        return null;
    }

    private static bool Contains(string text, string value) =>
        text.Contains(value, StringComparison.OrdinalIgnoreCase);
}
