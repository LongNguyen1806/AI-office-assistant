import { useEffect, useState } from 'react';
import { ExternalLink, LoaderCircle, LogIn, LogOut, UserRound, Users, X } from 'lucide-react';
import { postToHost } from '../../bridge/hostBridge';
import { useUiStore } from '../../store/useUiStore';
import { QuotaSection } from './QuotaSection';

/**
 * Settings → Tài khoản: who agy is signed in as, sign-in, sign-out and account switch. The host does them through
 * agy itself (the browser opens Google's sign-in page; no terminal) and reports back when they are done, so there is
 * nothing to refresh by hand. agy's sign-in is shared with Antigravity IDE, so the confirmation says so.
 */
export function AccountSection() {
  const status = useUiStore((s) => s.accountStatus);
  const settingsOpen = useUiStore((s) => s.activeModal === 'settings');
  const [confirming, setConfirming] = useState<null | 'logout' | 'switchAccount'>(null);

  // Opening Settings asks for the usage limits (the host re-fetches them when older than a minute).
  useEffect(() => {
    if (settingsOpen) postToHost('setupAction', { action: 'quota' });
  }, [settingsOpen]);

  const state = status?.state ?? 'unknown';
  const busy = status?.busy ?? null;
  const hint = status?.hint ?? null;

  const line =
    busy === 'login'
      ? 'Đang chờ bạn đăng nhập trên trình duyệt…'
      : busy === 'logout'
        ? 'Đang đăng xuất…'
        : busy === 'switch'
          ? 'Đang đổi tài khoản…'
          : state === 'ready'
            ? status?.account
              ? <>Đang đăng nhập: <b>{status.account}</b></>
              : 'Đã đăng nhập'
            : state === 'loginRequired'
              ? 'Chưa đăng nhập'
              : state === 'agyMissing'
                ? 'Chưa cài agy (Antigravity CLI)'
                : state === 'offline'
                  ? 'Mất kết nối tới máy chủ Antigravity — đang tự thử lại'
                  : status?.checking
                    ? 'Đang kiểm tra…'
                    : 'Chưa kiểm tra';

  const run = (action: 'logout' | 'switchAccount') => {
    setConfirming(null);
    postToHost('setupAction', { action });
  };

  return (
    <div className="account-section">
      <div className="account-head">
        <UserRound size={15} className="account-icon" />
        <span className="account-title">Tài khoản Antigravity</span>
      </div>
      <div className="account-line" role="status" aria-live="polite">
        {busy && <LoaderCircle size={13} className="spin account-spin" />}
        {line}
      </div>
      {hint && <div className="account-hint">{hint}</div>}

      {busy ? (
        <div className="account-actions">
          {status?.loginUrl && (
            <button type="button" className="btn-secondary" onClick={() => postToHost('setupAction', { action: 'openLoginUrl' })}>
              <ExternalLink size={13} /> Mở trang đăng nhập
            </button>
          )}
          <button type="button" className="btn-secondary" onClick={() => postToHost('setupAction', { action: 'cancelAccount' })}>
            <X size={13} /> Hủy
          </button>
        </div>
      ) : confirming ? (
        <div className="account-confirm" role="alertdialog" aria-label="Xác nhận đăng xuất">
          <p>
            {confirming === 'switchAccount' ? 'Đổi tài khoản sẽ đăng xuất' : 'Đăng xuất'} khỏi Antigravity trên máy
            này — áp dụng cho cả Antigravity IDE và agy, không chỉ add-in. Lượt chat đang chạy sẽ dừng.
          </p>
          <div className="account-actions">
            <button type="button" className="btn-secondary" onClick={() => setConfirming(null)}>
              Hủy
            </button>
            <button type="button" className="btn-cta" onClick={() => run(confirming)}>
              {confirming === 'switchAccount' ? 'Đăng xuất & chọn tài khoản khác' : 'Đăng xuất'}
            </button>
          </div>
        </div>
      ) : state === 'ready' ? (
        <div className="account-actions">
          <button type="button" className="btn-secondary" onClick={() => setConfirming('switchAccount')}>
            <Users size={13} /> Đổi tài khoản
          </button>
          <button type="button" className="btn-secondary" onClick={() => setConfirming('logout')}>
            <LogOut size={13} /> Đăng xuất
          </button>
        </div>
      ) : state === 'loginRequired' ? (
        <div className="account-actions">
          <button type="button" className="btn-cta" onClick={() => postToHost('setupAction', { action: 'login' })}>
            <LogIn size={13} /> Đăng nhập
          </button>
        </div>
      ) : null}

      {status?.state === 'ready' && !busy && <QuotaSection />}
    </div>
  );
}
