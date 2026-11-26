import { postToHost } from '../../bridge/hostBridge';
import { useSessionStore } from '../../store/useSessionStore';
import { useUiStore } from '../../store/useUiStore';
import { ModalBackdrop } from './ModalBackdrop';

export function HistoryModal() {
  const activeModal = useUiStore((s) => s.activeModal);
  const closeModal = useUiStore((s) => s.closeModal);

  const sessions = useSessionStore((s) => s.sessions);
  const activeSessionId = useSessionStore((s) => s.activeSessionId);
  const totalStorageBytes = useSessionStore((s) => s.totalStorageBytes);

  return (
    <ModalBackdrop id="historyModal" isOpen={activeModal === 'history'} onClose={closeModal}>
      <h3 className="modal-title">Lịch sử phiên chat</h3>
      <div id="storageInfo" style={{ fontSize: '11px', color: 'var(--text-secondary)', marginBottom: '8px' }}>
        {`Tổng dung lượng lưu trữ: ${(totalStorageBytes / 1024).toFixed(1)} KB (${sessions.length} phiên)`}
      </div>

      <div id="sessionList" className="session-list">
        {!sessions.length ? (
          <div style={{ fontSize: '12px', color: 'var(--text-secondary)' }}>Chưa có phiên nào được lưu.</div>
        ) : (
          sessions.map((s) => {
            const fileName = (s.documentPath || 'Tài liệu chưa lưu').split(/[\\/]/).pop() || 'Tài liệu chưa lưu';
            return (
              <div key={s.id} className={'session-item' + (s.id === activeSessionId ? ' active' : '')}>
                <div style={{ overflow: 'hidden' }}>
                  <div
                    style={{
                      fontWeight: 700,
                      color: 'var(--text-heading)',
                      whiteSpace: 'nowrap',
                      overflow: 'hidden',
                      textOverflow: 'ellipsis'
                    }}
                  >
                    {fileName}
                  </div>
                  <div style={{ fontSize: '10.5px', color: 'var(--text-muted)' }}>
                    {`${s.messageCount} tin nhắn · ${(s.sizeBytes / 1024).toFixed(1)} KB`}
                  </div>
                </div>
                <div style={{ display: 'flex', gap: '4px', flexShrink: 0 }}>
                  <button
                    type="button"
                    className="btn-xs"
                    onClick={() => postToHost('switchSession', { sessionId: s.id })}
                  >
                    Mở
                  </button>
                  <button
                    type="button"
                    className="btn-xs"
                    style={{ color: '#B91C1C' }}
                    onClick={() => postToHost('deleteSession', { sessionId: s.id })}
                  >
                    Xóa
                  </button>
                </div>
              </div>
            );
          })
        )}
      </div>

      <div style={{ display: 'flex', justifyContent: 'space-between', gap: '8px' }}>
        <button
          id="btnClearAllSessions"
          type="button"
          className="btn-secondary"
          style={{ color: '#B91C1C' }}
          onClick={() => postToHost('clearAllSessions')}
        >
          Xóa tất cả
        </button>
        <button id="btnCloseHistory" type="button" className="btn-secondary" onClick={closeModal}>
          Đóng
        </button>
      </div>
    </ModalBackdrop>
  );
}
