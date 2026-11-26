import { useEffect, useMemo, useState } from 'react';
import { Hand, PenLine, X } from 'lucide-react';
import { useLogStore } from '../../store/useLogStore';

/** Tools that change the open document (Office is busy and must not be touched meanwhile). */
const WRITE_TOOLS = new Set(['office_run_script', 'office_run_saved_tool', 'office_edit_text']);
/** Tools that read the open document (Office is busy too, but nothing changes). */
const READ_TOOLS = new Set(['office_query', 'office_read_document', 'office_inspect_visual']);
const INPUT_DISCARDED = 'office_input_discarded';
const NOTICE_MS = 10000;

/**
 * While the AI works in Word/Excel/PowerPoint, Office's window is busy (the edit runs on its UI thread): clicks and
 * typing do nothing until it finishes, and the add-in drops them instead of replaying them into the changed
 * document. This banner says so while it happens, and afterwards when something was dropped.
 */
export function OfficeBusyBanner() {
  const logs = useLogStore((s) => s.logs);
  const [dismissedId, setDismissedId] = useState<string | null>(null);
  const [, setTick] = useState(0);

  const busy = useMemo(() => {
    for (let i = logs.length - 1; i >= 0; i--) {
      const l = logs[i];
      if (l?.level === 'running' && l.category === 'mcp') {
        if (WRITE_TOOLS.has(l.toolName)) return 'write' as const;
        if (READ_TOOLS.has(l.toolName)) return 'read' as const;
      }
    }
    return null;
  }, [logs]);

  const notice = useMemo(() => {
    for (let i = logs.length - 1; i >= 0; i--) {
      const l = logs[i];
      if (l?.toolName === INPUT_DISCARDED) {
        const age = Date.now() - Date.parse(l.timestampUtc);
        return Number.isFinite(age) && age < NOTICE_MS ? l : null;
      }
    }
    return null;
  }, [logs]);

  // Re-render once the notice has expired so it disappears by itself.
  useEffect(() => {
    if (!notice) return undefined;
    const left = NOTICE_MS - (Date.now() - Date.parse(notice.timestampUtc));
    const timer = window.setTimeout(() => setTick((n) => n + 1), Math.max(250, left));
    return () => window.clearTimeout(timer);
  }, [notice]);

  if (busy) {
    return (
      <div className="busy-banner" role="status" aria-live="polite">
        <PenLine size={15} className="busy-icon" />
        <span className="busy-text">
          {busy === 'write'
            ? 'AI đang ghi trực tiếp vào tài liệu — tạm đừng bấm hay gõ vào cửa sổ Office; thao tác lúc này sẽ bị bỏ qua.'
            : 'AI đang đọc tài liệu — cửa sổ Office có thể chưa phản hồi trong giây lát.'}
        </span>
      </div>
    );
  }

  if (notice && notice.id !== dismissedId) {
    return (
      <div className="busy-banner notice" role="status" aria-live="polite">
        <Hand size={15} className="busy-icon" />
        <span className="busy-text">{notice.summary}</span>
        <button type="button" className="o-iconbtn sm" aria-label="Đóng thông báo" title="Đóng" onClick={() => setDismissedId(notice.id)}>
          <X size={14} />
        </button>
      </div>
    );
  }

  return null;
}
