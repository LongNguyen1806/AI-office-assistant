import { useEffect, useRef } from 'react';
import { useChatStore } from '../../store/useChatStore';
import { isSafeImageDataUrl } from '../../utils/imageUtils';

let pinHideTimer: number | null = null;

export function cancelHidePinTooltip(): void {
  if (pinHideTimer !== null) {
    window.clearTimeout(pinHideTimer);
    pinHideTimer = null;
  }
}

export function scheduleHidePinTooltip(): void {
  cancelHidePinTooltip();
  pinHideTimer = window.setTimeout(() => {
    pinHideTimer = null;
    useChatStore.getState().setPinTooltip(null);
  }, 180);
}

export function showPinTooltipForElement(
  el: HTMLElement | null,
  fullText: string,
  heading: string,
  images: Array<{ label: string; mimeType?: string; thumbnailDataUrl?: string | null }> = []
): void {
  if (!el || (!fullText && !images.length)) return;
  cancelHidePinTooltip();
  const r = el.getBoundingClientRect();
  useChatStore.getState().setPinTooltip({
    fullText,
    heading,
    images: images.map((img) => ({
      label: img.label,
      mimeType: img.mimeType || 'image/png',
      thumbnailDataUrl: img.thumbnailDataUrl ?? null
    })),
    anchorRect: {
      top: r.top,
      bottom: r.bottom,
      left: r.left,
      width: r.width,
      height: r.height
    }
  });
}

export function PinTooltip() {
  const pinTooltip = useChatStore((s) => s.pinTooltip);
  const setPinTooltip = useChatStore((s) => s.setPinTooltip);
  const popupRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    if (!pinTooltip) return;
    const onResize = () => setPinTooltip(null);
    const onMouseDown = (e: MouseEvent) => {
      const target = e.target as Node | null;
      if (popupRef.current && target && !popupRef.current.contains(target)) {
        const anchorEl = (target as HTMLElement)?.closest?.('.pin-hover-target');
        if (!anchorEl) {
          setPinTooltip(null);
        }
      }
    };
    window.addEventListener('resize', onResize);
    document.addEventListener('mousedown', onMouseDown);
    return () => {
      window.removeEventListener('resize', onResize);
      document.removeEventListener('mousedown', onMouseDown);
    };
  }, [pinTooltip, setPinTooltip]);

  useEffect(() => {
    const el = popupRef.current;
    if (!el || !pinTooltip) return;
    el.scrollTop = 0;
    const margin = 8;
    const r = pinTooltip.anchorRect;
    const p = el.getBoundingClientRect();
    let top = r.top - p.height - 6;
    if (top < margin) {
      top = Math.min(r.bottom + 6, window.innerHeight - p.height - margin);
    }
    const left = Math.min(Math.max(margin, r.left), window.innerWidth - p.width - margin);
    el.style.top = `${Math.max(margin, top)}px`;
    el.style.left = `${Math.max(margin, left)}px`;
  }, [pinTooltip]);

  if (!pinTooltip) {
    return <div ref={popupRef} id="pinPopup" className="pin-popup" role="tooltip" />;
  }

  const safeThumbs = pinTooltip.images.filter((i) => isSafeImageDataUrl(i.thumbnailDataUrl));

  return (
    <div
      ref={popupRef}
      id="pinPopup"
      className="pin-popup show"
      role="tooltip"
      onMouseEnter={cancelHidePinTooltip}
      onMouseLeave={scheduleHidePinTooltip}
    >
      <div className="pin-popup-head">{pinTooltip.heading || 'Nội dung đã ghim'}</div>
      {safeThumbs.length > 0 && (
        <div className="pin-popup-thumbs">
          {safeThumbs.map((imgInfo, idx) => (
            <img
              key={idx}
              className="pin-popup-thumb"
              src={imgInfo.thumbnailDataUrl!}
              alt={imgInfo.label || 'Ảnh đã ghim'}
            />
          ))}
        </div>
      )}
      <div className="pin-popup-body">{pinTooltip.fullText}</div>
    </div>
  );
}
