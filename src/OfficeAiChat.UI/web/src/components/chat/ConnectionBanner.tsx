import { LoaderCircle, WifiOff } from 'lucide-react';
import { useUiStore } from '../../store/useUiStore';

/** agy cannot reach Google's servers. The host re-checks every few seconds by itself; typing stays possible. */
export function ConnectionBanner() {
  const status = useUiStore((s) => s.accountStatus);
  if (status?.state !== 'offline') return null;

  return (
    <div className="busy-banner" role="status" aria-live="polite">
      <WifiOff size={15} className="busy-icon" />
      <span className="busy-text">
        Không kết nối được máy chủ Antigravity — kiểm tra mạng (Wi-Fi, proxy, tường lửa). Add-in tự thử lại mỗi 5 giây.
      </span>
      <LoaderCircle size={14} className="spin busy-icon" aria-hidden="true" />
    </div>
  );
}
