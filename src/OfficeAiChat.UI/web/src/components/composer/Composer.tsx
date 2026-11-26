import { ArrowUp, AtSign, Check, ChevronDown, File, Image as ImageIcon, Pin, Quote, Square, X } from 'lucide-react';
import { useEffect, useMemo, useRef, useState } from 'react';
import { postToHost } from '../../bridge/hostBridge';
import { cancelScheduledStreamRender, getRawAiText, resetRawAiText } from '../../bridge/hostDispatcher';
import { useChatStore } from '../../store/useChatStore';
import { useSessionStore } from '../../store/useSessionStore';
import { useUiStore } from '../../store/useUiStore';
import { isSafeImageDataUrl, pinSnippet, readPendingImageFiles } from '../../utils/imageUtils';
import { buildMergedModelGroups } from '../../utils/modelsCatalog';
import { QuotaBars } from '../quota/QuotaBars';
import { scheduleHidePinTooltip, showPinTooltipForElement } from '../chat/PinTooltip';

const MAX_TEXTAREA_PX = 140;

export function Composer() {
  const chatInput = useChatStore((s) => s.chatInput);
  const setChatInput = useChatStore((s) => s.setChatInput);
  const insertMention = useChatStore((s) => s.insertMention);
  const isGenerating = useChatStore((s) => s.isGenerating);
  const currentPin = useChatStore((s) => s.currentPin);
  const pendingImages = useChatStore((s) => s.pendingImages);
  const addPendingImages = useChatStore((s) => s.addPendingImages);
  const removePendingImage = useChatStore((s) => s.removePendingImage);
  const appendUserAndStartAi = useChatStore((s) => s.appendUserAndStartAi);
  const clearActiveAiMessage = useChatStore((s) => s.clearActiveAiMessage);
  const showAlert = useChatStore((s) => s.showAlert);
  const hideAlert = useChatStore((s) => s.hideAlert);
  const focusInputSeq = useChatStore((s) => s.focusInputSeq);

  const files = useSessionStore((s) => s.linkedFiles);
  const selectedModel = useUiStore((s) => s.selectedModel);
  const discoveredModels = useUiStore((s) => s.discoveredModels);
  const setSelectedModel = useUiStore((s) => s.setSelectedModel);

  const [dragOver, setDragOver] = useState(false);
  const [modelOpen, setModelOpen] = useState(false);
  const [mentionDismissedFor, setMentionDismissedFor] = useState<string | null>(null);
  const textareaRef = useRef<HTMLTextAreaElement>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);
  const pinRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    if (focusInputSeq > 0) {
      textareaRef.current?.focus();
    }
  }, [focusInputSeq]);

  // Auto-grow the textarea up to MAX_TEXTAREA_PX.
  useEffect(() => {
    const ta = textareaRef.current;
    if (!ta) return;
    ta.style.height = 'auto';
    ta.style.height = Math.min(ta.scrollHeight, MAX_TEXTAREA_PX) + 'px';
  }, [chatInput]);

  // Opening the model list shows the account's usage limits on top (re-fetched when older than a minute).
  useEffect(() => {
    if (modelOpen) postToHost('setupAction', { action: 'quota' });
  }, [modelOpen]);

  useEffect(() => {
    if (!modelOpen) return;
    const onDown = (e: MouseEvent) => {
      if (!(e.target as HTMLElement).closest('.o-model-pop, [data-model-btn]')) setModelOpen(false);
    };
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setModelOpen(false);
    };
    document.addEventListener('mousedown', onDown);
    document.addEventListener('keydown', onKey);
    return () => {
      document.removeEventListener('mousedown', onDown);
      document.removeEventListener('keydown', onKey);
    };
  }, [modelOpen]);

  const mentionMatches = useMemo(() => {
    if (mentionDismissedFor === chatInput) return [];
    const lastAt = chatInput.lastIndexOf('@');
    if (lastAt >= 0 && !chatInput.slice(lastAt).includes(' ')) {
      const q = chatInput.slice(lastAt + 1).toLowerCase();
      return files.filter((f) => f.toLowerCase().includes(q)).slice(0, 6);
    }
    return [];
  }, [chatInput, files, mentionDismissedFor]);

  const modelGroups = useMemo(
    () => buildMergedModelGroups(discoveredModels, selectedModel),
    [discoveredModels, selectedModel]
  );
  const selectedModelName =
    modelGroups.flatMap((g) => g.options).find((o) => o.id === selectedModel)?.displayName || selectedModel;

  const handleImageFiles = async (fileList: FileList | File[] | null | undefined) => {
    if (!fileList || !fileList.length) return;
    const { added, errors } = await readPendingImageFiles(fileList, useChatStore.getState().pendingImages.length);
    if (added.length > 0) {
      addPendingImages(added);
    }
    if (errors.length > 0) {
      showAlert(errors[0]);
    }
  };

  const handleSend = () => {
    hideAlert();
    const text = chatInput.trim();
    const outgoing = pendingImages.slice();
    if (!text && !outgoing.length) {
      showAlert('Vui lòng nhập yêu cầu hoặc đính kèm ảnh.');
      return;
    }

    const displayText = text || 'Hãy xem và phân tích hình ảnh đính kèm.';
    const pinnedText = currentPin ? currentPin.text : null;
    const bubbleImages = outgoing.map((i) => ({
      label: i.label,
      mimeType: 'image/png',
      thumbnailDataUrl: i.dataUrl
    }));

    cancelScheduledStreamRender();
    resetRawAiText();
    appendUserAndStartAi(displayText, pinnedText, bubbleImages);

    postToHost('sendPrompt', {
      prompt: text,
      model: selectedModel,
      images: outgoing.map((i) => ({ dataUrl: i.dataUrl, label: i.label }))
    });
  };

  const handleSendOrStop = () => {
    if (isGenerating) {
      postToHost('cancelPrompt');
      cancelScheduledStreamRender();
      clearActiveAiMessage(true, getRawAiText());
      resetRawAiText();
    } else {
      handleSend();
    }
  };

  // Pinned selection summary
  const pinImages = Array.isArray(currentPin?.images) ? currentPin!.images! : [];
  const pinThumb = pinImages.find((i) => i && isSafeImageDataUrl(i.thumbnailDataUrl));
  const pinWhere = [currentPin?.appType, currentPin?.locationLabel].filter(Boolean).join(' · ');
  const pinCounts: string[] = [];
  if ((currentPin?.wordCount || 0) > 0) pinCounts.push(`${currentPin!.wordCount} từ`);
  if (pinImages.length > 0) pinCounts.push(`${pinImages.length} ảnh`);
  const pinLoc = [currentPin?.locationLabel, ...pinCounts].filter(Boolean).join(' · ');
  const pinHeading = pinWhere ? `Đã ghim · ${pinWhere}` : 'Nội dung đã ghim';
  const showPin = () => {
    if (currentPin) showPinTooltipForElement(pinRef.current, currentPin.text || '', pinHeading, pinImages);
  };

  const hasAttachments = Boolean(currentPin) || pendingImages.length > 0;

  return (
    <footer className="o-cmp">
      {mentionMatches.length > 0 && (
        <div id="mentionDropdown" className="o-pop" role="listbox" aria-label="Chèn file">
          <div className="o-pop-h">File trong thư mục liên kết</div>
          {mentionMatches.map((name, i) => (
            <button
              key={name}
              type="button"
              role="option"
              aria-selected={i === 0}
              className={'o-pop-item' + (i === 0 ? ' active' : '')}
              onMouseDown={(e) => e.preventDefault()}
              onClick={() => insertMention(name)}
            >
              <File size={14} />
              <span>{name}</span>
            </button>
          ))}
        </div>
      )}

      {modelOpen && (
        <div className="o-pop o-model-pop" role="listbox" aria-label="Chọn model">
          <div className="o-model-quota">
            <QuotaBars compact selectedModelText={`${selectedModel} ${selectedModelName}`} />
          </div>
          {modelGroups.map((group) => (
            <div key={group.label}>
              <div className="o-pop-h">{group.label}</div>
              {group.options.map((opt) => (
                <button
                  key={opt.id}
                  type="button"
                  role="option"
                  aria-selected={opt.id === selectedModel}
                  className="o-pop-item"
                  onClick={() => {
                    setSelectedModel(opt.id);
                    postToHost('selectionChanged', { defaultModel: opt.id });
                    setModelOpen(false);
                  }}
                >
                  <span>{opt.displayName}</span>
                  {opt.id === selectedModel && (
                    <span className="ok">
                      <Check size={14} />
                    </span>
                  )}
                </button>
              ))}
            </div>
          ))}
        </div>
      )}

      <div
        className={'o-card' + (dragOver ? ' drag' : '')}
        onDragOver={(e) => {
          if (e.dataTransfer && Array.from(e.dataTransfer.types || []).includes('Files')) {
            e.preventDefault();
            setDragOver(true);
          }
        }}
        onDragLeave={() => setDragOver(false)}
        onDrop={(e) => {
          setDragOver(false);
          if (e.dataTransfer?.files?.length) {
            const hasImg = Array.from(e.dataTransfer.files).some((f) => f.type?.startsWith('image/'));
            if (hasImg) {
              e.preventDefault();
              void handleImageFiles(e.dataTransfer.files);
            }
          }
        }}
      >
        {hasAttachments && (
          <div className="o-attach">
            {currentPin && (
              <div
                ref={pinRef}
                id="pinBar"
                className="o-pin pin-hover-target"
                tabIndex={0}
                onMouseEnter={showPin}
                onMouseLeave={scheduleHidePinTooltip}
                onFocus={showPin}
                onBlur={scheduleHidePinTooltip}
                onClick={showPin}
              >
                <span className="th" aria-hidden="true">
                  {pinThumb ? <img src={pinThumb.thumbnailDataUrl!} alt="" /> : <Quote size={14} />}
                </span>
                <span className="meta">
                  <b id="pinLabel">{pinSnippet(currentPin.text) || '(vùng trống)'}</b>
                  {pinLoc && <span id="pinLoc">{pinLoc}</span>}
                </span>
                <button
                  id="btnUnpin"
                  type="button"
                  className="o-iconbtn sm"
                  title="Bỏ ghim"
                  aria-label="Bỏ ghim"
                  onClick={(e) => {
                    e.stopPropagation();
                    scheduleHidePinTooltip();
                    postToHost('unpinSelection');
                  }}
                >
                  <X size={14} />
                </button>
              </div>
            )}
            {pendingImages.map((img) => (
              <div key={img.id} className="o-img" title={img.label}>
                <img src={img.dataUrl} alt={img.label} />
                <button
                  type="button"
                  className="rm"
                  aria-label={`Gỡ ${img.label}`}
                  onClick={() => removePendingImage(img.id)}
                >
                  <X size={11} />
                </button>
              </div>
            ))}
          </div>
        )}

        <textarea
          ref={textareaRef}
          id="chatInput"
          className="o-ta"
          rows={1}
          placeholder="Hỏi hoặc giao việc cho AI… gõ @ để chèn file"
          aria-label="Nhập yêu cầu"
          value={chatInput}
          onChange={(e) => setChatInput(e.target.value)}
          onKeyDown={(e) => {
            if (e.key === 'Enter' && !e.shiftKey) {
              e.preventDefault();
              if (mentionMatches.length > 0) insertMention(mentionMatches[0]);
              else handleSend();
            } else if (e.key === 'Escape' && mentionMatches.length > 0) {
              setMentionDismissedFor(chatInput);
            }
          }}
          onPaste={(e) => {
            const items = e.clipboardData?.items ? Array.from(e.clipboardData.items) : [];
            const imgFiles = items
              .filter((it) => it.kind === 'file' && it.type?.startsWith('image/'))
              .map((it) => it.getAsFile())
              .filter((f): f is globalThis.File => Boolean(f));
            if (imgFiles.length > 0) {
              e.preventDefault();
              void handleImageFiles(imgFiles);
            }
          }}
        />

        <div className="o-tb">
          <input
            ref={fileInputRef}
            id="imageFileInput"
            type="file"
            accept="image/png,image/jpeg,image/webp,image/gif,image/bmp"
            multiple
            style={{ display: 'none' }}
            onChange={(e) => {
              void handleImageFiles(e.target.files);
              e.target.value = '';
            }}
          />
          <button
            id="btnAttachImage"
            type="button"
            className="o-iconbtn"
            title="Đính kèm hoặc dán ảnh (Ctrl+V)"
            aria-label="Đính kèm ảnh"
            onClick={() => fileInputRef.current?.click()}
          >
            <ImageIcon size={16} />
          </button>
          <button
            id="btnPinSelection"
            type="button"
            className={'o-tb-label hide-narrow' + (currentPin ? ' on' : '')}
            title="Lấy đoạn hoặc hình ảnh đang chọn trong tài liệu"
            onClick={() => postToHost('pinSelection')}
          >
            <Pin size={16} />
            <span>{currentPin ? 'Ghim lại' : 'Ghim vùng chọn'}</span>
          </button>
          <button
            type="button"
            className="o-iconbtn"
            title="Chèn file (@)"
            aria-label="Chèn file"
            onClick={() => {
              setMentionDismissedFor(null);
              setChatInput(chatInput + (chatInput && !/\s$/.test(chatInput) ? ' ' : '') + '@');
              textareaRef.current?.focus();
            }}
          >
            <AtSign size={16} />
          </button>
          <span className="sp" />
          <button
            type="button"
            className="o-tb-label o-model"
            data-model-btn
            aria-haspopup="listbox"
            aria-expanded={modelOpen}
            title={`Model AI: ${selectedModelName}`}
            onClick={() => setModelOpen((v) => !v)}
          >
            <span>{selectedModelName}</span>
            <ChevronDown size={14} />
          </button>
          <button
            id="btnSend"
            type="button"
            className={'o-send' + (isGenerating ? ' stop' : '')}
            aria-label={isGenerating ? 'Dừng' : 'Gửi'}
            title={isGenerating ? 'Dừng xử lý' : 'Gửi (Enter)'}
            onClick={handleSendOrStop}
          >
            {isGenerating ? <Square size={12} fill="currentColor" strokeWidth={0} /> : <ArrowUp size={16} />}
          </button>
        </div>
      </div>
    </footer>
  );
}
