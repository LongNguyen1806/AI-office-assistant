import { useEffect, useMemo, useState } from 'react';
import { postToHost } from '../../bridge/hostBridge';
import { useSessionStore } from '../../store/useSessionStore';
import { useUiStore } from '../../store/useUiStore';
import { renderMarkdownHtml } from '../../utils/markdown';
import { ModalBackdrop } from './ModalBackdrop';

const NOTES_TEMPLATE =
  '## 1. Nguồn tài liệu & Mục tiêu\n- \n\n' +
  '## 2. Quy tắc & Chuẩn định dạng áp dụng\n- \n\n' +
  '## 3. Ràng buộc / Vùng không được sửa\n- \n\n' +
  '## 4. Tiến độ & Nhật ký điều chỉnh\n- ';

export function NotesModal() {
  const activeModal = useUiStore((s) => s.activeModal);
  const closeModal = useUiStore((s) => s.closeModal);

  const sessionNotes = useSessionStore((s) => s.sessionNotes);
  const notesMode = useSessionStore((s) => s.notesMode);
  const notesNotice = useSessionStore((s) => s.notesNotice);
  const setSessionNotes = useSessionStore((s) => s.setSessionNotes);
  const setNotesMode = useSessionStore((s) => s.setNotesMode);
  const showNotesNotice = useSessionStore((s) => s.showNotesNotice);

  const isOpen = activeModal === 'notes';
  const [draft, setDraft] = useState(sessionNotes);

  useEffect(() => {
    if (isOpen) {
      setDraft(sessionNotes || '');
    }
  }, [isOpen, sessionNotes]);

  const viewHtml = useMemo(() => {
    const md = (sessionNotes || '').trim();
    return md
      ? renderMarkdownHtml(md)
      : '<p style="color:var(--text-muted);margin:0;">Chưa có ghi chú cho phiên chat này. Chuyển sang tab <strong>Chỉnh sửa</strong> để tự thêm quy tắc, hoặc AI sẽ tự ghi nhận khi làm việc nhiều lượt.</p>';
  }, [sessionNotes]);

  return (
    <ModalBackdrop
      id="notesModal"
      isOpen={isOpen}
      onClose={closeModal}
      ariaLabelledBy="notesModalHeading"
      wide
    >
      <h3 id="notesModalHeading" className="modal-title">
        Bảng Ghi Chú AI trong phiên
      </h3>
      <p className="tools-subtitle">
        Ghi nhớ quy tắc định dạng, vùng không được sửa và tiến độ của riêng phiên chat này. AI tự đọc &amp; cập nhật khi làm việc nhiều lượt.
      </p>

      {notesNotice && (
        <div id="notesNotice" className={'tools-notice show ' + (notesNotice.ok ? 'ok' : 'err')} role="status">
          {notesNotice.message}
        </div>
      )}

      <div className="notes-tabs" id="notesModeRow">
        <button
          type="button"
          className={'tools-filter-btn' + (notesMode === 'view' ? ' active' : '')}
          onClick={() => setNotesMode('view')}
        >
          Xem (Markdown)
        </button>
        <button
          type="button"
          className={'tools-filter-btn' + (notesMode === 'edit' ? ' active' : '')}
          onClick={() => {
            setDraft(sessionNotes || '');
            setNotesMode('edit');
          }}
        >
          Chỉnh sửa
        </button>
      </div>

      {notesMode === 'view' ? (
        <div
          id="notesViewBox"
          className="notes-view-box md-body"
          dangerouslySetInnerHTML={{ __html: viewHtml }}
        />
      ) : (
        <textarea
          id="notesEditor"
          className="notes-editor"
          placeholder="Nhập các quy tắc, chuẩn định dạng, hoặc ràng buộc AI cần nhớ xuyên suốt phiên này..."
          value={draft}
          onChange={(e) => setDraft(e.target.value)}
        />
      )}

      <div className="tools-footer" style={{ marginTop: '10px' }}>
        <div className="tools-footer-left">
          <button
            id="btnInsertNotesTemplate"
            type="button"
            className="btn-xs"
            onClick={() => {
              const base = (notesMode === 'edit' ? draft : sessionNotes).trim();
              setDraft(base ? `${base}\n\n${NOTES_TEMPLATE}` : NOTES_TEMPLATE);
              setNotesMode('edit');
            }}
          >
            Chèn khung mẫu
          </button>
          <button
            id="btnClearSessionNotes"
            type="button"
            className="btn-xs"
            style={{ color: '#B91C1C' }}
            onClick={() => {
              postToHost('clearSessionNotes');
              setSessionNotes('', false);
              setDraft('');
              showNotesNotice(true, 'Đã xóa ghi chú phiên hiện tại.');
            }}
          >
            Xóa ghi chú
          </button>
        </div>
        <div style={{ display: 'flex', gap: '6px' }}>
          {notesMode === 'edit' && (
            <button
              id="btnSaveSessionNotes"
              type="button"
              className="btn-cta"
              style={{ padding: '4px 10px', fontSize: '11px' }}
              onClick={() => {
                postToHost('saveSessionNotes', { content: draft });
                setSessionNotes(draft, Boolean(draft.trim()));
                setNotesMode('view');
                showNotesNotice(true, 'Đã lưu ghi chú cho phiên hiện tại.');
              }}
            >
              Lưu ghi chú
            </button>
          )}
          <button id="btnCloseNotes" type="button" className="btn-secondary" onClick={closeModal}>
            Đóng
          </button>
        </div>
      </div>
    </ModalBackdrop>
  );
}
