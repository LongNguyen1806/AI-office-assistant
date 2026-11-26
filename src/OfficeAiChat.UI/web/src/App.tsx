import { ChatStream } from './components/chat/ChatStream';
import { SetupCard } from './components/chat/SetupCard';
import { ContentApprovalCard } from './components/chat/ContentApprovalCard';
import { OfficeBusyBanner } from './components/chat/OfficeBusyBanner';
import { ConnectionBanner } from './components/chat/ConnectionBanner';
import { QuotaBanner } from './components/chat/QuotaBanner';
import { useEffect } from 'react';
import { postToHost } from './bridge/hostBridge';
import { PinTooltip } from './components/chat/PinTooltip';
import { Composer } from './components/composer/Composer';
import { FolderBar } from './components/layout/FolderBar';
import { Header } from './components/layout/Header';
import { InlineAlert } from './components/layout/InlineAlert';
import { ActivityLogDrawer } from './components/log/ActivityLogDrawer';
import { HistoryModal } from './components/modals/HistoryModal';
import { NotesModal } from './components/modals/NotesModal';
import { SettingsModal } from './components/modals/SettingsModal';
import { SkillsModal } from './components/modals/SkillsModal';
import { ToolsModal } from './components/modals/ToolsModal';
import { useEscapeModal } from './hooks/useEscapeModal';

export function App() {
  useEscapeModal();

  // Coming back to the pane re-checks a sign-in older than a minute (e.g. signed out in Antigravity IDE).
  useEffect(() => {
    const onFocus = () => postToHost('setupAction', { action: 'focusCheck' });
    window.addEventListener('focus', onFocus);
    return () => window.removeEventListener('focus', onFocus);
  }, []);

  return (
    <div className="opt">
      <Header />
      <FolderBar />
      <SetupCard />
      <ConnectionBanner />
      <QuotaBanner />
      <ChatStream />
      <ContentApprovalCard />
      <OfficeBusyBanner />
      <InlineAlert />
      <ActivityLogDrawer />
      <Composer />
      <PinTooltip />
      <HistoryModal />
      <ToolsModal />
      <SkillsModal />
      <NotesModal />
      <SettingsModal />
    </div>
  );
}
