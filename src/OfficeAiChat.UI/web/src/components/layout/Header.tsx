import { Ellipsis, History, Moon, Notebook, Plus, Settings, Sparkles, Sun, Terminal, Trash2, Wrench, Zap } from 'lucide-react';
import { useEffect, useState } from 'react';
import { postToHost } from '../../bridge/hostBridge';
import { useLibraryStore } from '../../store/useLibraryStore';
import { useChatStore } from '../../store/useChatStore';
import { useLogStore } from '../../store/useLogStore';
import { useSessionStore } from '../../store/useSessionStore';
import { useUiStore } from '../../store/useUiStore';
import { summarizeTurn } from '../../utils/turnStatus';

export function Header() {
  const appType = useUiStore((s) => s.appType);
  const theme = useUiStore((s) => s.theme);
  const setTheme = useUiStore((s) => s.setTheme);
  const openModal = useUiStore((s) => s.openModal);

  const hasSessionNotes = useSessionStore((s) => s.hasSessionNotes);
  const setNotesMode = useSessionStore((s) => s.setNotesMode);
  const hideNotesNotice = useSessionStore((s) => s.hideNotesNotice);
  const hideSkillsNotice = useLibraryStore((s) => s.hideSkillsNotice);
  const hideToolsNotice = useLibraryStore((s) => s.hideToolsNotice);

  const logs = useLogStore((s) => s.logs);
  const drawerVisible = useLogStore((s) => s.drawerVisible);
  const setDrawerVisible = useLogStore((s) => s.setDrawerVisible);
  const setDrawerOpen = useLogStore((s) => s.setDrawerOpen);

  const [menuOpen, setMenuOpen] = useState(false);

  useEffect(() => {
    if (!menuOpen) return;
    const onDown = (e: MouseEvent) => {
      if (!(e.target as HTMLElement).closest('.o-menu, [data-menu-btn]')) setMenuOpen(false);
    };
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setMenuOpen(false);
    };
    document.addEventListener('mousedown', onDown);
    document.addEventListener('keydown', onKey);
    return () => {
      document.removeEventListener('mousedown', onDown);
      document.removeEventListener('keydown', onKey);
    };
  }, [menuOpen]);

  const isGenerating = useChatStore((s) => s.isGenerating);
  // Red only when the latest turn really failed (a step the AI recovered from is not an error for the user).
  const turn = summarizeTurn(logs, isGenerating);
  const hasError = turn.state === 'failed';
  const logDot = turn.state === 'running' ? 'run' : hasError ? 'err' : logs.length ? '' : 'idle';
  const themeLabel = theme === 'dark' ? 'Chuyển sang giao diện sáng' : 'Chuyển sang giao diện tối';

  const toggleTheme = () => {
    const next = theme === 'dark' ? 'light' : 'dark';
    setTheme(next);
    postToHost('selectionChanged', { uiTheme: next });
  };

  return (
    <>
      <header className="o-hd">
        <div className="o-brand">
          <span className="o-logo" aria-hidden="true">
            <Sparkles size={15} strokeWidth={2} />
          </span>
          <span className="o-brand-name">Office AI</span>
          <span id="hostTag" className="o-host">
            {appType}
          </span>
        </div>
        <div className="o-hd-actions">
          <button type="button" className="o-iconbtn" title={themeLabel} aria-label={themeLabel} onClick={toggleTheme}>
            {theme === 'dark' ? <Sun size={16} strokeWidth={2} /> : <Moon size={16} strokeWidth={2} />}
          </button>
          <button
            id="btnHistory"
            type="button"
            className="o-iconbtn"
            title="Lịch sử phiên chat"
            aria-label="Lịch sử phiên chat"
            onClick={() => {
              postToHost('listSessions');
              openModal('history');
            }}
          >
            <History size={16} strokeWidth={2} />
          </button>
          <button
            id="btnNewChat"
            type="button"
            className="o-iconbtn"
            title="Phiên chat mới"
            aria-label="Phiên chat mới"
            onClick={() => postToHost('newSession')}
          >
            <Plus size={16} strokeWidth={2} />
          </button>
          <button
            type="button"
            className="o-iconbtn"
            data-menu-btn
            aria-haspopup="menu"
            aria-expanded={menuOpen}
            aria-label="Thêm"
            title="Thêm"
            onClick={() => setMenuOpen((v) => !v)}
          >
            <Ellipsis size={16} strokeWidth={2} />
            {hasError && !drawerVisible && <span className="badge-dot" />}
          </button>
        </div>
      </header>

      {menuOpen && (
        <div className="o-menu" role="menu" onClick={() => setMenuOpen(false)}>
          <button
            id="btnSkills"
            type="button"
            className="o-menu-item"
            role="menuitem"
            onClick={() => {
              hideSkillsNotice();
              openModal('skills');
              postToHost('listSkills');
            }}
          >
            <Zap size={16} /> Kỹ năng (Skills)
          </button>
          <button
            id="btnTools"
            type="button"
            className="o-menu-item"
            role="menuitem"
            onClick={() => {
              hideToolsNotice();
              openModal('tools');
              postToHost('listTools');
            }}
          >
            <Wrench size={16} /> Kho công cụ
          </button>
          <button
            id="btnNotes"
            type="button"
            className="o-menu-item"
            role="menuitem"
            onClick={() => {
              hideNotesNotice();
              setNotesMode('view');
              openModal('notes');
              postToHost('getSessionNotes');
            }}
          >
            <Notebook size={16} /> Ghi chú phiên
            {hasSessionNotes && <span className="dot" title="Phiên này đã có ghi chú" />}
          </button>
          <button
            id="btnLog"
            type="button"
            className="o-menu-item"
            role="menuitem"
            onClick={() => {
              setDrawerVisible(true);
              setDrawerOpen(true);
            }}
          >
            <Terminal size={16} /> Nhật ký AI
            <span className={'dot ' + logDot} />
          </button>
          <button id="btnSettings" type="button" className="o-menu-item" role="menuitem" onClick={() => openModal('settings')}>
            <Settings size={16} /> Cài đặt
          </button>
          <div className="o-menu-sep" />
          <button
            id="btnDeleteSession"
            type="button"
            className="o-menu-item danger"
            role="menuitem"
            onClick={() => postToHost('deleteCurrentSession')}
          >
            <Trash2 size={16} /> Xóa phiên hiện tại…
          </button>
        </div>
      )}
    </>
  );
}
