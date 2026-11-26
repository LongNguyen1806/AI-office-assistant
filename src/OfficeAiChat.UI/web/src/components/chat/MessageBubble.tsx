import { memo, useEffect, useMemo, useRef, useState } from 'react';
import { Check, CircleCheck, Copy, Eraser, LoaderCircle, Quote, Sparkles, Undo2 } from 'lucide-react';
import { postToHost } from '../../bridge/hostBridge';
import { useChatStore } from '../../store/useChatStore';
import type { UiChatItem } from '../../types/models';
import { isSafeImageDataUrl, pinSnippet } from '../../utils/imageUtils';
import { renderMarkdownHtml, stripOfficeEdit } from '../../utils/markdown';
import { scheduleHidePinTooltip, showPinTooltipForElement } from './PinTooltip';

interface MessageBubbleProps {
  item: UiChatItem;
}

function copyToClipboard(text: string) {
  if (window.chrome?.webview) {
    postToHost('copyText', { text });
  } else {
    void navigator.clipboard?.writeText(text);
  }
}

function MessageBubbleInner({ item }: MessageBubbleProps) {
  const setEditActionState = useChatStore((s) => s.setEditActionState);
  const pinQuoteRef = useRef<HTMLDivElement>(null);
  const [nowTick, setNowTick] = useState<number>(() => Date.now());
  const [copied, setCopied] = useState(false);

  useEffect(() => {
    if (!item.isStreaming || !item.streamStatusText || !item.streamStatusStartedAt) {
      return;
    }
    setNowTick(Date.now());
    const timer = window.setInterval(() => setNowTick(Date.now()), 1000);
    return () => window.clearInterval(timer);
  }, [item.isStreaming, item.streamStatusText, item.streamStatusStartedAt]);

  const cleanedText = useMemo(() => stripOfficeEdit(item.content || ''), [item.content]);

  const renderedAssistantHtml = useMemo(() => {
    if (item.role !== 'assistant') return '';
    if (item.isStreaming) {
      return cleanedText ? renderMarkdownHtml(cleanedText) : '';
    }
    if (cleanedText) {
      return renderMarkdownHtml(cleanedText);
    }
    return item.autoApplied
      ? '<p>Đã cập nhật nội dung trực tiếp vào tài liệu.</p>'
      : '<p><em>(Không nhận được nội dung phản hồi từ AI.)</em></p>';
  }, [item.role, item.isStreaming, item.autoApplied, cleanedText]);

  const handleCopy = (text: string) => {
    copyToClipboard(text);
    setCopied(true);
    window.setTimeout(() => setCopied(false), 1200);
  };

  if (item.role === 'user') {
    const images = Array.isArray(item.images) ? item.images : [];
    const snippet = item.pinnedSnippet || '';
    const showSnippet = () => showPinTooltipForElement(pinQuoteRef.current, snippet, 'Nội dung đã ghim');

    return (
      <div className="o-msg user">
        <div className="o-bubble">
          {snippet && (
            <div
              ref={pinQuoteRef}
              className="o-quote pin-hover-target"
              tabIndex={0}
              onMouseEnter={showSnippet}
              onMouseLeave={scheduleHidePinTooltip}
              onFocus={showSnippet}
              onBlur={scheduleHidePinTooltip}
              onClick={showSnippet}
            >
              <Quote size={14} />
              <div>
                <b>Đã ghim</b>
                <span>{pinSnippet(snippet)}</span>
              </div>
            </div>
          )}

          {images.length > 0 && (
            <div className="o-msg-images">
              {images.map((imgInfo, idx) =>
                imgInfo && isSafeImageDataUrl(imgInfo.thumbnailDataUrl) ? (
                  <img
                    key={idx}
                    src={imgInfo.thumbnailDataUrl!}
                    alt={imgInfo.label || 'Ảnh đính kèm'}
                    title={imgInfo.label || 'Ảnh đính kèm'}
                  />
                ) : imgInfo && imgInfo.label ? (
                  <span key={idx} className="badge">
                    {`🖼 ${imgInfo.label}`}
                  </span>
                ) : null
              )}
            </div>
          )}

          {item.content}
        </div>
      </div>
    );
  }

  let livePillText = '';
  if (item.isStreaming) {
    if (item.streamStatusText && item.streamStatusStartedAt) {
      const secs = Math.max(0, Math.floor((nowTick - item.streamStatusStartedAt) / 1000));
      const mmss = `${Math.floor(secs / 60)}:${String(secs % 60).padStart(2, '0')}`;
      livePillText = item.streamStatusText.startsWith('⏳')
        ? `${item.streamStatusText} (đã chờ ${mmss})`
        : `${item.streamStatusText} · ${mmss}`;
    } else if (/<office_script\b/i.test(item.content)) {
      livePillText = 'Đang chạy công cụ Office trực tiếp trên tài liệu...';
    } else if (/<office_query\b/i.test(item.content)) {
      livePillText = 'Đang đọc trực tiếp dữ liệu & biểu đồ từ tài liệu...';
    } else if (/<office_edit\b/i.test(item.content)) {
      livePillText = 'Đang ghi nội dung chuẩn định dạng vào tài liệu...';
    }
  }

  let statusTitle = 'Đã sửa vào tài liệu (tô vàng nhẹ)';
  if (item.editActionState === 'cleared') {
    statusTitle = 'Đã giữ thay đổi & bỏ màu vàng';
  } else if (item.editActionState === 'undone') {
    statusTitle = 'Đã gửi lệnh hoàn tác về tài liệu';
  } else if (item.appliedAction === 'history') {
    statusTitle = 'Phiên cũ: đã áp dụng vào tài liệu';
  } else if (item.appliedAction === 'script') {
    statusTitle = 'Đã chạy công cụ trên tài liệu';
  } else if (item.appliedAction === 'insert') {
    statusTitle = 'Đã chèn vào tài liệu (tô vàng nhẹ)';
  }

  return (
    <div id={item.id} className="o-msg assistant">
      <div className="o-who">
        <span className="o-logo xs" aria-hidden="true">
          <Sparkles size={11} />
        </span>
        Office AI
      </div>
      <div className="o-bubble">
        {item.isStreaming && !renderedAssistantHtml ? (
          <span className="o-typing" aria-label="Đang đọc ngữ cảnh & xử lý">
            <i />
            <i />
            <i />
          </span>
        ) : (
          <div className="md-body" dangerouslySetInnerHTML={{ __html: renderedAssistantHtml }} />
        )}

        {livePillText && (
          <div className="o-live">
            <LoaderCircle size={12} />
            <span>{livePillText}</span>
          </div>
        )}

        {!item.isStreaming && item.autoApplied && (
          <div className="o-edit">
            <div className="o-edit-title">
              <CircleCheck size={14} />
              {statusTitle}
            </div>
            {item.appliedAction !== 'history' && (
              <div className="o-edit-actions">
                <button
                  type="button"
                  className="o-btn sm primary"
                  disabled={item.editActionState === 'cleared'}
                  onClick={() => {
                    postToHost('clearHighlight');
                    setEditActionState(item.id, 'cleared');
                  }}
                >
                  <Eraser size={13} /> Xong
                </button>
                <button
                  type="button"
                  className="o-btn sm"
                  disabled={item.editActionState === 'undone'}
                  onClick={() => {
                    postToHost('undoLastEdit');
                    setEditActionState(item.id, 'undone');
                  }}
                >
                  <Undo2 size={13} /> Hoàn tác
                </button>
              </div>
            )}
          </div>
        )}
      </div>
      {!item.isStreaming && cleanedText && (
        <div className="o-msg-actions">
          <button
            type="button"
            className={'o-iconbtn sm' + (copied ? ' ok' : '')}
            aria-label="Sao chép câu trả lời"
            title="Sao chép"
            onClick={() => handleCopy(cleanedText)}
          >
            {copied ? <Check size={14} /> : <Copy size={14} />}
          </button>
        </div>
      )}
    </div>
  );
}

export const MessageBubble = memo(MessageBubbleInner);
