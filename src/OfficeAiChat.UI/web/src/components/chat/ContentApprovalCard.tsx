import { Ban, Check, FilePen, ShieldAlert, Type } from 'lucide-react';
import { postToHost } from '../../bridge/hostBridge';
import { useUiStore } from '../../store/useUiStore';

/**
 * Two kinds of questions, both asked while the script is stopped and the document unchanged/restored:
 * - 'external': the AI wants to write content that makes Office act outside the document on its own (a WEBSERVICE
 *   formula, an INCLUDETEXT field...). Allow once, write it as plain text, or refuse.
 * - 'original': the AI wants to change the document's ORIGINAL data (values, formulas, formatting, deleting or
 *   renaming sheets, replacing pinned text). Approve (the script runs again) or not (the AI must leave it alone).
 */
export function ContentApprovalCard() {
  const approvals = useUiStore((s) => s.contentApprovals);
  const remove = useUiStore((s) => s.removeContentApproval);
  if (!approvals.length) return null;

  const current = approvals[0];
  const answer = (decision: 'allow' | 'asText' | 'deny') => {
    postToHost('contentApprovalDecision', { id: current.id, decision });
    remove(current.id);
  };

  if (current.kind === 'original') {
    return (
      <section className="approval-card" role="alertdialog" aria-live="assertive" aria-labelledby="approvalTitle">
        <div className="approval-head">
          <span className="approval-icon" aria-hidden="true">
            <FilePen size={16} strokeWidth={2} />
          </span>
          <h3 id="approvalTitle" className="approval-title">
            AI muốn sửa dữ liệu gốc của tài liệu
          </h3>
        </div>

        <p className="approval-text">
          <b>{current.where}:</b> {current.reason}.
        </p>
        {current.content && <pre className="approval-content">{current.content}</pre>}
        <p className="approval-hint">
          Tài liệu chưa bị thay đổi. Duyệt thì AI làm tiếp và sửa dữ liệu này (vẫn hoàn tác được); không duyệt thì AI
          phải giữ nguyên dữ liệu gốc.
        </p>

        <div className="approval-actions">
          <button type="button" className="o-btn primary" onClick={() => answer('allow')}>
            <Check size={14} strokeWidth={2} /> Duyệt
          </button>
          <button type="button" className="o-btn danger" onClick={() => answer('deny')}>
            <Ban size={14} strokeWidth={2} /> Không duyệt
          </button>
        </div>
        {approvals.length > 1 && <p className="approval-more">Còn {approvals.length - 1} yêu cầu khác đang chờ.</p>}
      </section>
    );
  }

  return (
    <section className="approval-card" role="alertdialog" aria-live="assertive" aria-labelledby="approvalTitle">
      <div className="approval-head">
        <span className="approval-icon" aria-hidden="true">
          <ShieldAlert size={16} strokeWidth={2} />
        </span>
        <h3 id="approvalTitle" className="approval-title">
          AI muốn ghi nội dung truy cập bên ngoài tài liệu
        </h3>
      </div>

      <p className="approval-text">
        <b>{current.where}:</b> {current.reason}.
      </p>
      <pre className="approval-content">{current.content}</pre>
      {current.destination ? (
        <p className="approval-text">
          Office sẽ tự kết nối tới: <b className="approval-dest">{current.destination}</b>
        </p>
      ) : (
        <p className="approval-text">Địa chỉ đích được ghép từ dữ liệu trong tài liệu, hãy xem kỹ nội dung trên.</p>
      )}
      <p className="approval-hint">
        Chỉ cho phép khi chính bạn yêu cầu việc này. Nếu nội dung đến từ file hay tài liệu bên ngoài mà bạn không chủ
        động yêu cầu, hãy từ chối.
      </p>

      <div className="approval-actions">
        <button type="button" className="o-btn primary" onClick={() => answer('allow')}>
          <Check size={14} strokeWidth={2} /> Cho phép lần này
        </button>
        {current.canWriteAsText && (
          <button
            type="button"
            className="o-btn"
            title="Ghi đúng nội dung này nhưng ở dạng chữ, Office không chạy nó"
            onClick={() => answer('asText')}
          >
            <Type size={14} strokeWidth={2} /> Ghi dạng chữ
          </button>
        )}
        <button type="button" className="o-btn danger" onClick={() => answer('deny')}>
          <Ban size={14} strokeWidth={2} /> Từ chối
        </button>
      </div>
      {approvals.length > 1 && <p className="approval-more">Còn {approvals.length - 1} yêu cầu khác đang chờ.</p>}
    </section>
  );
}
