import { useEffect, useMemo, useRef, useState } from 'react';
import { postToHost } from '../../bridge/hostBridge';
import { useLibraryStore } from '../../store/useLibraryStore';
import { useUiStore } from '../../store/useUiStore';
import { ModalBackdrop } from './ModalBackdrop';

function normalizeToolStatus(status: string): 'DISABLED' | 'CANDIDATE' | 'VERIFIED' {
  if (status === 'DISABLED') return 'DISABLED';
  if (status === 'CANDIDATE') return 'CANDIDATE';
  return 'VERIFIED';
}

export function ToolsModal() {
  const activeModal = useUiStore((s) => s.activeModal);
  const closeModal = useUiStore((s) => s.closeModal);

  const tools = useLibraryStore((s) => s.tools);
  const appType = useLibraryStore((s) => s.toolsAppType);
  const filter = useLibraryStore((s) => s.toolsFilter);
  const search = useLibraryStore((s) => s.toolsSearch);
  const toolCodes = useLibraryStore((s) => s.toolCodes);
  const openCodeToolIds = useLibraryStore((s) => s.openCodeToolIds);
  const notice = useLibraryStore((s) => s.toolsNotice);

  const setFilter = useLibraryStore((s) => s.setToolsFilter);
  const setSearch = useLibraryStore((s) => s.setToolsSearch);
  const toggleToolCodePreview = useLibraryStore((s) => s.toggleToolCodePreview);
  const removeCachedTool = useLibraryStore((s) => s.removeCachedTool);

  const isOpen = activeModal === 'tools';

  const [pendingDeleteId, setPendingDeleteId] = useState<string | null>(null);
  const deleteTimerRef = useRef<number | null>(null);

  useEffect(() => {
    if (!isOpen) {
      setPendingDeleteId(null);
      if (deleteTimerRef.current !== null) {
        window.clearTimeout(deleteTimerRef.current);
        deleteTimerRef.current = null;
      }
    }
  }, [isOpen]);

  const filteredTools = useMemo(() => {
    const query = search.trim().toLowerCase();
    return tools.filter((t) => {
      const normStatus = normalizeToolStatus(t.status);
      if (filter !== 'all' && normStatus !== filter) {
        return false;
      }
      if (!query) return true;
      const haystack = [
        t.toolId || '',
        t.name || '',
        t.description || '',
        Array.isArray(t.tags) ? t.tags.join(' ') : ''
      ]
        .join(' ')
        .toLowerCase();
      return haystack.includes(query);
    });
  }, [tools, filter, search]);

  const handleDeleteClick = (toolId: string) => {
    if (pendingDeleteId === toolId) {
      if (deleteTimerRef.current !== null) {
        window.clearTimeout(deleteTimerRef.current);
        deleteTimerRef.current = null;
      }
      setPendingDeleteId(null);
      removeCachedTool(toolId);
      postToHost('deleteTool', { toolId });
      return;
    }

    if (deleteTimerRef.current !== null) {
      window.clearTimeout(deleteTimerRef.current);
    }
    setPendingDeleteId(toolId);
    deleteTimerRef.current = window.setTimeout(() => {
      deleteTimerRef.current = null;
      setPendingDeleteId(null);
    }, 3500);
  };

  return (
    <ModalBackdrop
      id="toolsModal"
      isOpen={isOpen}
      onClose={closeModal}
      ariaLabelledBy="toolsModalHeading"
      wide
    >
      <h3 id="toolsModalHeading" className="modal-title">
        Kho công cụ AI · <span id="toolsModalApp">{appType}</span>
      </h3>
      <p className="tools-subtitle">
        AI tự động lựa chọn công cụ phù hợp theo ngữ cảnh và độ tin cậy khi xử lý yêu cầu của bạn.
      </p>

      {notice && (
        <div id="toolsNotice" className={'tools-notice show ' + (notice.ok ? 'ok' : 'err')} role="status">
          {notice.message}
        </div>
      )}

      <div className="tools-toolbar">
        <input
          id="toolsSearchInput"
          className="tools-search-input"
          type="text"
          placeholder="Tìm theo tên, mã công cụ hoặc từ khóa..."
          value={search}
          onChange={(e) => setSearch(e.target.value)}
        />
        <div className="tools-filter-row" id="toolsFilterRow">
          {(
            [
              ['all', 'Tất cả'],
              ['VERIFIED', 'Đã xác thực'],
              ['CANDIDATE', 'Thử nghiệm'],
              ['DISABLED', 'Đã tắt']
            ] as const
          ).map(([key, label]) => (
            <button
              key={key}
              type="button"
              className={'tools-filter-btn' + (filter === key ? ' active' : '')}
              onClick={() => setFilter(key)}
            >
              {label}
            </button>
          ))}
        </div>
      </div>

      <div id="toolsList" className="tools-list">
        {!filteredTools.length ? (
          <div style={{ fontSize: '12px', color: 'var(--text-secondary)', padding: '8px 2px' }}>
            {tools.length === 0
              ? 'Kho công cụ đang trống. Bấm "Khôi phục mẫu" để nạp bộ công cụ chuẩn.'
              : 'Không có công cụ nào khớp bộ lọc hiện tại.'}
          </div>
        ) : (
          filteredTools.map((t) => {
            const normStatus = normalizeToolStatus(t.status);
            const isDisabled = normStatus === 'DISABLED';
            const isRead = t.kind === 'read_query';
            const isPython = t.kind === 'python_script';
            const isCodeOpen = !!openCodeToolIds[t.toolId];
            const cachedCode = toolCodes[t.toolId];
            const sourceLabel = t.savedBy === 'USER' ? 'Mẫu / Người dùng' : 'AI tự học';

            return (
              <div key={t.toolId} className={'tool-card' + (isDisabled ? ' disabled' : '')}>
                <div className="tool-card-head">
                  <div className="tool-name">{t.name || t.toolId}</div>
                  <div className="tool-badges">
                    <span className={'tool-badge ' + (isRead || isPython ? 'kind-read' : 'kind-write')}>
                      {isPython ? 'Python' : isRead ? 'Đọc' : 'Ghi'}
                    </span>
                    <span
                      className={
                        'tool-badge ' +
                        (normStatus === 'DISABLED'
                          ? 'status-disabled'
                          : normStatus === 'CANDIDATE'
                            ? 'status-candidate'
                            : 'status-verified')
                      }
                    >
                      {normStatus === 'DISABLED'
                        ? 'Đã tắt'
                        : normStatus === 'CANDIDATE'
                          ? 'Thử nghiệm'
                          : 'Đã xác thực'}
                    </span>
                    {t.integrityValid === false && (
                      <span className="tool-badge status-tampered">Sai SHA-256</span>
                    )}
                  </div>
                </div>

                <div className="tool-meta">
                  {`${t.toolId} · v${t.version || 1} · Chạy ${t.useCount || 0} (${t.successCount || 0} OK) · ${sourceLabel}`}
                </div>

                {t.description && <div className="tool-desc">{t.description}</div>}

                {Array.isArray(t.parametersSchema) && t.parametersSchema.length > 0 && (
                  <div className="tool-args">
                    {'Tham số: ' +
                      t.parametersSchema.map((p) => `${p.name}(${p.type || 'string'})`).join(', ')}
                  </div>
                )}

                <div className="tool-actions">
                  <button
                    type="button"
                    className="btn-xs"
                    onClick={() => {
                      const nextOpen = toggleToolCodePreview(t.toolId);
                      if (nextOpen && !toolCodes[t.toolId]) {
                        postToHost('getToolCode', { toolId: t.toolId });
                      }
                    }}
                  >
                    {isCodeOpen ? 'Ẩn code' : 'Xem code'}
                  </button>
                  <button
                    type="button"
                    className="btn-xs"
                    onClick={() =>
                      postToHost('toggleToolEnabled', { toolId: t.toolId, enabled: isDisabled })
                    }
                  >
                    {isDisabled ? 'Bật lại' : 'Tắt'}
                  </button>
                  <button
                    type="button"
                    className="btn-xs"
                    style={{ color: '#B91C1C' }}
                    onClick={() => handleDeleteClick(t.toolId)}
                  >
                    {pendingDeleteId === t.toolId ? 'Xác nhận xóa?' : 'Xóa'}
                  </button>
                </div>

                {isCodeOpen && (
                  <pre className="tool-code-preview">
                    {cachedCode
                      ? cachedCode.found
                        ? cachedCode.code
                        : '(Không tìm thấy mã nguồn script.cs)'
                      : 'Đang tải mã nguồn C#...'}
                  </pre>
                )}
              </div>
            );
          })
        )}
      </div>

      <div className="tools-footer">
        <div className="tools-footer-left">
          <button id="btnExportTools" type="button" className="btn-xs" onClick={() => postToHost('exportTools')}>
            Xuất .json
          </button>
          <button id="btnImportTools" type="button" className="btn-xs" onClick={() => postToHost('importTools')}>
            Nhập .json
          </button>
          <button
            id="btnRestoreSeeds"
            type="button"
            className="btn-xs"
            onClick={() => postToHost('restoreSeedTools')}
          >
            Khôi phục mẫu
          </button>
        </div>
        <button id="btnCloseTools" type="button" className="btn-secondary" onClick={closeModal}>
          Đóng
        </button>
      </div>
    </ModalBackdrop>
  );
}
