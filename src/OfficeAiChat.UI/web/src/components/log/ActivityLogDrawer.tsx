import { Check, ChevronDown, ChevronRight, CircleAlert, Copy, Dot, LoaderCircle, TriangleAlert, X } from 'lucide-react';
import { useEffect, useRef } from 'react';
import { postToHost } from '../../bridge/hostBridge';
import { useChatStore } from '../../store/useChatStore';
import { useLogStore } from '../../store/useLogStore';
import { useUiStore } from '../../store/useUiStore';
import { summarizeTurn } from '../../utils/turnStatus';
import {
  buildDiagnosticLogText,
  buildSingleLogText,
  copyDiagnosticText,
  formatLogClock,
  formatLogDuration
} from '../../utils/diagnosticLog';

function LevelIcon({ level }: { level: string }) {
  if (level === 'success') return <Check size={14} />;
  if (level === 'error') return <CircleAlert size={14} />;
  if (level === 'warn') return <TriangleAlert size={14} />;
  if (level === 'running') return <LoaderCircle size={14} />;
  return <Dot size={14} />;
}

export function ActivityLogDrawer() {
  const logs = useLogStore((s) => s.logs);
  const drawerVisible = useLogStore((s) => s.drawerVisible);
  const drawerOpen = useLogStore((s) => s.drawerOpen);
  const filter = useLogStore((s) => s.filter);
  const expandedLogIds = useLogStore((s) => s.expandedLogIds);
  const copyFeedback = useLogStore((s) => s.copyFeedback);

  const setDrawerVisible = useLogStore((s) => s.setDrawerVisible);
  const setDrawerOpen = useLogStore((s) => s.setDrawerOpen);
  const setFilter = useLogStore((s) => s.setFilter);
  const toggleExpandedLog = useLogStore((s) => s.toggleExpandedLog);
  const clearLogs = useLogStore((s) => s.clearLogs);
  const showCopyFeedback = useLogStore((s) => s.showCopyFeedback);

  const appType = useUiStore((s) => s.appType);
  const selectedModel = useUiStore((s) => s.selectedModel);

  const listRef = useRef<HTMLDivElement>(null);

  const isGenerating = useChatStore((s) => s.isGenerating);

  // The bar shows how the latest TURN went, not single steps: a step the AI recovered from is not an error
  // for the user. The list below keeps every step (errors included) as before.
  const status = summarizeTurn(logs, isGenerating);
  const errCount = logs.filter((l) => l.level === 'error').length;
  const failed = status.state === 'failed';

  let dot = 'idle';
  let barText = (
    <>
      <b>Nhật ký AI</b> · Sẵn sàng
    </>
  );
  if (status.state === 'running') {
    dot = 'run';
    barText = (
      <>
        <b>Đang chạy:</b> {status.detail}
      </>
    );
  } else if (status.state === 'done') {
    dot = '';
    const ms = status.durationMs;
    const dur = ms != null && ms >= 10_000 ? `${Math.round(ms / 1000)}s` : formatLogDuration(ms);
    barText = (
      <>
        <b>Hoàn tất</b> · {status.steps} bước{dur ? ` · ${dur}` : ''}
      </>
    );
  } else if (failed) {
    dot = 'err';
    barText = (
      <>
        <b>Lỗi</b> · {status.detail}
      </>
    );
  }

  const visibleLogs = logs.filter((l) => {
    if (filter === 'tools') return l.category === 'mcp' || l.category === 'script' || l.category === 'agent';
    if (filter === 'errors') return l.level === 'error' || l.level === 'warn';
    return true;
  });

  useEffect(() => {
    const listEl = listRef.current;
    if (!drawerOpen || !listEl) return;
    const nearBottom = listEl.scrollHeight - listEl.scrollTop - listEl.clientHeight < 36;
    if (nearBottom) {
      listEl.scrollTop = listEl.scrollHeight;
    }
  }, [drawerOpen, logs.length]);

  if (!drawerVisible) return null;

  const handleCopyAll = () => {
    const text = buildDiagnosticLogText(logs, appType, selectedModel);
    copyDiagnosticText(text, showCopyFeedback);
  };

  return (
    <section
      id="activityLogDrawer"
      className={'o-log' + (drawerOpen ? ' open' : '') + (failed ? ' has-error' : '')}
      aria-label="Nhật ký hoạt động AI"
    >
      <div className="o-log-bar">
        <button
          type="button"
          className="o-log-toggle"
          aria-expanded={drawerOpen}
          title="Mở/thu gọn nhật ký chạy AI"
          onClick={() => setDrawerOpen(!drawerOpen)}
        >
          <span className={'o-ldot ' + dot} aria-hidden="true" />
          <span id="logBarText" className="o-log-text">
            {barText}
          </span>
          {status.state === 'running' && (
            <span id="logCountBadge" className="o-pill">
              {status.steps} bước
            </span>
          )}
          {failed && errCount > 0 && (
            <span id="logErrorBadge" className="o-pill err">
              {errCount} lỗi
            </span>
          )}
          <ChevronDown size={14} className="o-chev" />
        </button>
        <button
          id="btnCopyLogQuick"
          type="button"
          className={'o-iconbtn sm' + (copyFeedback?.ok ? ' ok' : '')}
          title="Sao chép toàn bộ nhật ký gửi kiểm tra"
          aria-label="Sao chép nhật ký"
          onClick={handleCopyAll}
        >
          {copyFeedback?.ok ? <Check size={14} /> : <Copy size={14} />}
        </button>
        <button
          type="button"
          className="o-iconbtn sm"
          title="Ẩn thanh nhật ký (mở lại trong menu ⋯)"
          aria-label="Ẩn nhật ký"
          onClick={() => {
            setDrawerVisible(false);
            setDrawerOpen(false);
          }}
        >
          <X size={14} />
        </button>
      </div>

      {drawerOpen && (
        <div className="o-log-body">
          <div className="o-log-tools">
            <div className="o-seg" role="group" aria-label="Lọc nhật ký">
              {(
                [
                  ['all', 'Tất cả'],
                  ['tools', 'Công cụ'],
                  ['errors', 'Lỗi']
                ] as const
              ).map(([key, label]) => (
                <button key={key} type="button" aria-pressed={filter === key} onClick={() => setFilter(key)}>
                  {label}
                </button>
              ))}
            </div>
            <span className="sp" />
            {copyFeedback && (
              <span className={'o-log-feedback' + (copyFeedback.ok ? '' : ' err')}>{copyFeedback.message}</span>
            )}
            <button id="btnCopyLog" type="button" className="o-btn sm" onClick={handleCopyAll}>
              <Copy size={12} /> Sao chép log
            </button>
            <button id="btnClearLog" type="button" className="o-btn sm" onClick={clearLogs}>
              Xóa
            </button>
          </div>

          <div ref={listRef} id="activityLogList" className="o-log-list">
            {!visibleLogs.length ? (
              <div className="o-log-empty">
                {logs.length ? 'Không có dòng nhật ký nào khớp bộ lọc hiện tại.' : 'Chưa có hoạt động nào trong phiên này.'}
              </div>
            ) : (
              visibleLogs.map((entry) => {
                const level = entry.level || 'info';
                const hasDetail = Boolean(entry.inputDetail || entry.outputDetail);
                const isOpen = !!expandedLogIds[entry.id];
                const durText = formatLogDuration(entry.durationMs);

                return (
                  <div key={entry.id} className={`o-lrow level-${level}`}>
                    <button
                      type="button"
                      className={'o-lrow-head' + (hasDetail ? ' clickable' : '')}
                      title={hasDetail ? 'Bấm để xem/ẩn Input & Output chi tiết' : undefined}
                      aria-expanded={hasDetail ? isOpen : undefined}
                      onClick={() => {
                        if (hasDetail) toggleExpandedLog(entry.id);
                      }}
                    >
                      <span className="ts">{formatLogClock(entry.timestampUtc)}</span>
                      <span className={'ic ' + level}>
                        <LevelIcon level={level} />
                      </span>
                      <span className="tool">{entry.toolName || entry.category || 'step'}</span>
                      <span className="sum">{entry.summary || ''}</span>
                      <span className="dur">{durText}</span>
                      <span className="caret">
                        {hasDetail ? isOpen ? <ChevronDown size={12} /> : <ChevronRight size={12} /> : null}
                      </span>
                    </button>

                    {hasDetail && isOpen && (
                      <div className="o-ldetail">
                        {entry.inputDetail && (
                          <>
                            <div className="lbl">Input / Code</div>
                            <pre>{entry.inputDetail}</pre>
                          </>
                        )}
                        {entry.outputDetail && (
                          <>
                            <div className="lbl">{level === 'error' ? 'Thông báo lỗi' : 'Output'}</div>
                            <pre className={level === 'error' ? 'err' : undefined}>{entry.outputDetail}</pre>
                          </>
                        )}
                        <button
                          type="button"
                          className="o-btn sm"
                          onClick={(e) => {
                            e.stopPropagation();
                            const single = buildSingleLogText(entry);
                            if (window.chrome?.webview) {
                              postToHost('copyText', { text: single });
                            } else {
                              copyDiagnosticText(single, showCopyFeedback);
                            }
                          }}
                        >
                          <Copy size={12} /> Sao chép bước này
                        </button>
                      </div>
                    )}
                  </div>
                );
              })
            )}
          </div>
        </div>
      )}
    </section>
  );
}
