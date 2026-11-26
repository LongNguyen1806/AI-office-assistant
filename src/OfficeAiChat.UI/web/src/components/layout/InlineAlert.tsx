import { TriangleAlert, X } from 'lucide-react';
import { useChatStore } from '../../store/useChatStore';

export function InlineAlert() {
  const inlineAlert = useChatStore((s) => s.inlineAlert);
  const hideAlert = useChatStore((s) => s.hideAlert);

  if (!inlineAlert) return null;

  return (
    <div id="inlineAlert" className="o-alert" role="alert">
      <TriangleAlert size={16} />
      <div id="inlineAlertText" className="txt">
        {inlineAlert}
      </div>
      <button type="button" className="o-iconbtn sm" aria-label="Đóng thông báo" title="Đóng" onClick={hideAlert}>
        <X size={14} />
      </button>
    </div>
  );
}
