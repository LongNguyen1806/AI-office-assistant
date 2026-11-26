import { useEffect, useState } from 'react';
import { postToHost } from '../../bridge/hostBridge';
import { useUiStore } from '../../store/useUiStore';
import { AccountSection } from './AccountSection';
import { ModalBackdrop } from './ModalBackdrop';

export function SettingsModal() {
  const activeModal = useUiStore((s) => s.activeModal);
  const settings = useUiStore((s) => s.settings);
  const selectedModel = useUiStore((s) => s.selectedModel);
  const applySettings = useUiStore((s) => s.applySettings);
  const closeModal = useUiStore((s) => s.closeModal);

  const isOpen = activeModal === 'settings';

  const [agyPath, setAgyPath] = useState(settings.agyExecutablePath);
  const [timeoutSec, setTimeoutSec] = useState(String(settings.timeoutSeconds || 300));
  const [retentionDays, setRetentionDays] = useState(String(settings.retentionMaxDays || 30));
  const [sandbox, setSandbox] = useState(settings.agySandbox === true);

  useEffect(() => {
    if (isOpen) {
      setAgyPath(settings.agyExecutablePath || '');
      setTimeoutSec(String(settings.timeoutSeconds || 300));
      setRetentionDays(String(settings.retentionMaxDays || 30));
      setSandbox(settings.agySandbox === true);
    }
  }, [isOpen, settings]);

  const handleSave = () => {
    const parsedTimeout = parseInt(timeoutSec, 10) || 300;
    const parsedRetention = parseInt(retentionDays, 10) || 30;
    const next = {
      agyExecutablePath: agyPath.trim(),
      timeoutSeconds: parsedTimeout,
      retentionMaxDays: parsedRetention,
      agySandbox: sandbox,
      defaultModel: selectedModel
    };
    applySettings(next);
    postToHost('saveSettings', next);
    closeModal();
  };

  return (
    <ModalBackdrop id="settingsModal" isOpen={isOpen} onClose={closeModal}>
      <h3 className="modal-title">Cài đặt</h3>

      <AccountSection />

      <div className="form-row">
        <label htmlFor="agyPathInput">Đường dẫn agy.exe</label>
        <input
          id="agyPathInput"
          type="text"
          value={agyPath}
          onChange={(e) => setAgyPath(e.target.value)}
        />
      </div>

      <div className="form-row">
        <label htmlFor="timeoutInput">Timeout (giây)</label>
        <input
          id="timeoutInput"
          type="number"
          min={10}
          max={1800}
          value={timeoutSec}
          onChange={(e) => setTimeoutSec(e.target.value)}
        />
      </div>

      <div className="form-row">
        <label htmlFor="retentionDaysInput">Tự xóa phiên cũ sau (ngày)</label>
        <input
          id="retentionDaysInput"
          type="number"
          min={1}
          max={365}
          value={retentionDays}
          onChange={(e) => setRetentionDays(e.target.value)}
        />
      </div>

      <div className="form-row">
        <label
          style={{
            display: 'flex',
            flexDirection: 'row',
            alignItems: 'center',
            gap: '8px',
            cursor: 'pointer'
          }}
        >
          <input
            id="agySandboxInput"
            type="checkbox"
            checked={sandbox}
            onChange={(e) => setSandbox(e.target.checked)}
            style={{ width: '16px', height: '16px', flex: '0 0 auto', margin: 0, padding: 0 }}
          />
          <span>Chạy agy trong sandbox (hạn chế lệnh terminal của AI)</span>
        </label>
      </div>

      <div style={{ display: 'flex', justifyContent: 'flex-end', gap: '8px', marginTop: '10px' }}>
        <button id="btnCloseSettings" type="button" className="btn-secondary" onClick={closeModal}>
          Đóng
        </button>
        <button id="btnSaveSettings" type="button" className="btn-cta" onClick={handleSave}>
          Lưu cấu hình
        </button>
      </div>

      <div
        className="app-credit"
        style={{
          marginTop: '12px',
          paddingTop: '10px',
          borderTop: '1px solid var(--line)',
          textAlign: 'center',
          fontSize: '11px',
          lineHeight: 1.5,
          color: 'var(--text-secondary)'
        }}
      >
        <div>
          Phát triển bởi <strong style={{ color: 'var(--text-heading)' }}>LongNguyen</strong>
        </div>
        <div>Vicons · FPT Aptech</div>
      </div>
    </ModalBackdrop>
  );
}
