import { AtSign, Image as ImageIcon, Pin, Sparkles } from 'lucide-react';
import { useChatStore } from '../../store/useChatStore';
import { useUiStore } from '../../store/useUiStore';

const SUGGESTIONS: Record<string, string[]> = {
  Word: ['Tóm tắt tài liệu này', 'Chuẩn hóa định dạng tiêu đề', 'Soát lỗi chính tả'],
  Excel: ['Tóm tắt bảng đang chọn', 'Tạo biểu đồ từ dữ liệu', 'Kiểm tra công thức lỗi'],
  PowerPoint: ['Đồng bộ font các slide', 'Tóm tắt bài trình bày', 'Kiểm tra chữ tràn khung']
};

const PIN_TARGET: Record<string, string> = {
  Word: 'đoạn văn/ảnh',
  Excel: 'vùng ô/biểu đồ',
  PowerPoint: 'hình/slide'
};

export function WelcomeCard() {
  const appType = useUiStore((s) => s.appType);
  const setChatInput = useChatStore((s) => s.setChatInput);
  const requestFocusInput = useChatStore((s) => s.requestFocusInput);

  const suggestions = SUGGESTIONS[appType] ?? SUGGESTIONS.Word;

  return (
    <div className="o-welcome">
      <span className="o-logo lg" aria-hidden="true">
        <Sparkles size={22} />
      </span>
      <h2>Bắt đầu với Office AI</h2>
      <p>Trợ lý đọc và chỉnh sửa trực tiếp tài liệu {appType} đang mở.</p>
      <div className="o-steps">
        <div className="o-step">
          <span className="n">
            <Pin size={14} />
          </span>
          <span>
            <b>Ghim vùng chọn</b> — tô chọn {PIN_TARGET[appType] ?? 'nội dung'} rồi bấm ghim (hoặc chuột phải → Ghim
            vào AI Chat).
          </span>
        </div>
        <div className="o-step">
          <span className="n">
            <ImageIcon size={14} />
          </span>
          <span>
            <b>Dán ảnh</b> bằng Ctrl+V hoặc kéo-thả vào khung chat.
          </span>
        </div>
        <div className="o-step">
          <span className="n">
            <AtSign size={14} />
          </span>
          <span>
            <b>Gõ @</b> để đưa file trong thư mục liên kết vào câu hỏi.
          </span>
        </div>
      </div>
      <div className="o-suggest">
        {suggestions.map((s) => (
          <button
            key={s}
            type="button"
            onClick={() => {
              setChatInput(s);
              requestFocusInput();
            }}
          >
            {s}
          </button>
        ))}
      </div>
    </div>
  );
}
