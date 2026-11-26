import { Download, ExternalLink, LoaderCircle, LogIn, X } from 'lucide-react';
import { postToHost } from '../../bridge/hostBridge';
import { useUiStore } from '../../store/useUiStore';

/**
 * First-run guide shown above the chat when agy (the Antigravity CLI the add-in runs on) is missing or not signed
 * in. Sign-in runs through agy itself: the browser opens Google's sign-in page, and the card disappears as soon as
 * agy reports the sign-in done — no terminal, nothing to refresh.
 */
export function SetupCard() {
  const status = useUiStore((s) => s.setupStatus);
  const account = useUiStore((s) => s.accountStatus);
  if (!status) return null;

  const missing = status.state === 'agyMissing';
  const signingIn = account?.busy === 'login' || account?.busy === 'switch';
  const hint = account?.hint ?? null;

  return (
    <section className="setup-card" role="status" aria-live="polite">
      <div className="setup-steps">
        <span className={'setup-step' + (missing ? ' current' : ' done')}>1. Cài agy</span>
        <span className="setup-step-sep">›</span>
        <span className={'setup-step' + (missing ? '' : ' current')}>2. Đăng nhập Google</span>
      </div>

      {missing ? (
        <>
          <h3 className="setup-title">Chưa cài agy trên máy này</h3>
          <p className="setup-text">
            Office AI chạy bằng <b>agy</b> (Antigravity CLI của Google). Bấm <b>Cài agy</b>: một cửa sổ PowerShell mở ra và
            chạy trình cài chính thức của Google, mất khoảng 1 phút. Cài xong, thẻ này tự chuyển sang bước đăng nhập.
          </p>
          {status.checking ? (
            <p className="setup-text">
              <LoaderCircle size={13} className="spin" /> Đang chờ cài xong…
            </p>
          ) : (
            <div className="setup-actions">
              <button type="button" className="o-btn primary" onClick={() => postToHost('setupAction', { action: 'installAgy' })}>
                <Download size={14} strokeWidth={2} /> Cài agy
              </button>
              <button type="button" className="o-btn sm" onClick={() => postToHost('setupAction', { action: 'openInstallDocs' })}>
                <ExternalLink size={12} strokeWidth={2} /> Hướng dẫn cài thủ công
              </button>
            </div>
          )}
        </>
      ) : signingIn ? (
        <>
          <h3 className="setup-title">Đang chờ bạn đăng nhập trên trình duyệt</h3>
          <p className="setup-text">
            {hint ?? 'Trình duyệt đã mở trang đăng nhập Google. Đăng nhập xong thì quay lại đây — thẻ này tự biến mất.'}
          </p>
          <div className="setup-actions">
            {account?.loginUrl && (
              <button type="button" className="o-btn sm" onClick={() => postToHost('setupAction', { action: 'openLoginUrl' })}>
                <ExternalLink size={12} strokeWidth={2} /> Mở lại trang đăng nhập
              </button>
            )}
            <button type="button" className="o-btn sm" onClick={() => postToHost('setupAction', { action: 'cancelAccount' })}>
              <X size={12} strokeWidth={2} /> Hủy
            </button>
          </div>
        </>
      ) : (
        <>
          <h3 className="setup-title">Cần đăng nhập Antigravity</h3>
          <p className="setup-text">
            Bấm <b>Đăng nhập</b>: trình duyệt mở trang đăng nhập Google, đăng nhập bằng tài khoản Google của bạn rồi quay
            lại đây.
          </p>
          {hint && <p className="setup-text setup-hint">{hint}</p>}
          <div className="setup-actions">
            <button type="button" className="o-btn primary" onClick={() => postToHost('setupAction', { action: 'login' })}>
              <LogIn size={14} strokeWidth={2} /> Đăng nhập
            </button>
          </div>
        </>
      )}
    </section>
  );
}
