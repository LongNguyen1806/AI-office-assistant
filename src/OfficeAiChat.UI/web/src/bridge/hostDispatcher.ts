import { subscribeHostMessages } from './hostBridge';
import { useChatStore } from '../store/useChatStore';
import { useLibraryStore } from '../store/useLibraryStore';
import { useLogStore } from '../store/useLogStore';
import { useSessionStore } from '../store/useSessionStore';
import { useUiStore } from '../store/useUiStore';

let rawAiText = '';
let rafId: number | null = null;
let throttleTimerId: number | null = null;
let lastRenderAt = 0;

export function getRawAiText(): string {
  return rawAiText;
}

export function resetRawAiText(): void {
  rawAiText = '';
}

export function cancelScheduledStreamRender(): void {
  if (rafId !== null) {
    cancelAnimationFrame(rafId);
    rafId = null;
  }
  if (throttleTimerId !== null) {
    window.clearTimeout(throttleTimerId);
    throttleTimerId = null;
  }
}

function scheduleStreamingRender(): void {
  if (!useChatStore.getState().activeAiMessageId) return;
  const minInterval = rawAiText.length > 1500 ? 90 : 0;
  const elapsed = performance.now() - lastRenderAt;

  const runFrame = () => {
    rafId = null;
    if (!useChatStore.getState().activeAiMessageId) return;
    lastRenderAt = performance.now();
    useChatStore.getState().setStreamingContent(rawAiText);
  };

  if (minInterval > 0 && elapsed < minInterval) {
    if (throttleTimerId === null) {
      throttleTimerId = window.setTimeout(() => {
        throttleTimerId = null;
        if (rafId === null) {
          rafId = requestAnimationFrame(runFrame);
        }
      }, minInterval - elapsed);
    }
    return;
  }

  if (rafId === null) {
    rafId = requestAnimationFrame(runFrame);
  }
}

export function initHostDispatcher(): () => void {
  return subscribeHostMessages((msg) => {
    const chat = useChatStore.getState();
    const session = useSessionStore.getState();
    const library = useLibraryStore.getState();
    const logStore = useLogStore.getState();
    const ui = useUiStore.getState();

    switch (msg.type) {
      case 'init': {
        const app = msg.appType || 'Word';
        ui.setAppType(app);
        ui.applySettings(msg.settings);
        library.setToolsList(library.tools, app);
        library.setSkillsList(library.skills, app, library.skillsEnabledCount, library.skillsEnabledBytes);
        session.setFolderState(msg.linkedFolderPath, msg.linkedFiles);
        chat.setCurrentPin(msg.currentPin ?? null);
        session.setHasSessionNotes(!!msg.hasSessionNotes);
        chat.setHistoryMessages(msg.messages || []);
        break;
      }

      case 'pinUpdated':
        chat.setCurrentPin(msg.pin);
        break;

      case 'folderUpdated':
        session.setFolderState(msg.linkedFolderPath, msg.linkedFiles);
        break;

      case 'streamChunk':
        if (chat.activeAiMessageId) {
          rawAiText += msg.delta || '';
          scheduleStreamingRender();
        }
        break;

      case 'streamStatus':
        chat.setStreamStatus(msg.status || '');
        break;

      case 'streamComplete': {
        cancelScheduledStreamRender();
        const fallbackText = msg.explanationText ?? msg.fullText ?? rawAiText;
        rawAiText = '';
        chat.finalizeAiMessage(fallbackText, !!msg.autoApplied, msg.appliedAction ?? null);
        break;
      }

      case 'streamError':
        cancelScheduledStreamRender();
        chat.clearActiveAiMessage(true, rawAiText);
        rawAiText = '';
        chat.showAlert(msg.error || 'Lỗi khi gọi agy CLI.');
        break;

      case 'sessionsList':
        session.setSessionsList(msg.sessions || [], msg.activeSessionId, msg.totalBytes || 0);
        break;

      case 'sessionLoaded':
        cancelScheduledStreamRender();
        chat.clearActiveAiMessage(false, '');
        rawAiText = '';
        chat.clearPendingImages();
        logStore.clearLogs();
        session.setSessionNotes('', !!msg.hasSessionNotes);
        chat.setHistoryMessages(msg.messages || []);
        session.setFolderState(msg.linkedFolderPath, msg.linkedFiles);
        chat.setCurrentPin(null);
        if (ui.activeModal === 'history') {
          ui.closeModal();
        }
        break;

      case 'alert':
        chat.showAlert(msg.message);
        break;

      case 'contentApproval':
        ui.addContentApproval({
          id: msg.id,
          reason: msg.reason,
          content: msg.content,
          destination: msg.destination,
          where: msg.where,
          canWriteAsText: !!msg.canWriteAsText,
          kind: msg.kind === 'original' ? 'original' : 'external'
        });
        break;

      case 'contentApprovalClosed':
        ui.removeContentApproval(msg.id);
        break;

      case 'accountStatus':
        ui.setAccountStatus({
          state: msg.state,
          account: msg.account ?? null,
          checking: !!msg.checking,
          busy: msg.busy ?? null,
          hint: msg.hint ?? null,
          loginUrl: msg.loginUrl ?? null
        });
        break;

      case 'quotaStatus':
        ui.setQuotaStatus({
          limits: msg.limits ?? [],
          credits: msg.credits ?? null,
          upgradeUrl: msg.upgradeUrl ?? null,
          fetchedAt: msg.fetchedAt ?? null,
          loading: !!msg.loading,
          error: msg.error ?? null
        });
        break;

      case 'setupStatus':
        ui.setSetupStatus(
          msg.state === 'ready'
            ? null
            : {
                state: msg.state,
                detail: msg.detail,
                installDocsUrl: msg.installDocsUrl,
                checking: !!msg.checking
              }
        );
        break;

      case 'modelsUpdated':
        ui.mergeDiscoveredModels(msg.models || []);
        if (msg.defaultModel && msg.defaultModel !== ui.selectedModel) {
          ui.setSelectedModel(msg.defaultModel);
        }
        break;

      case 'toolsList':
        library.setToolsList(msg.tools || [], msg.appType || ui.appType);
        break;

      case 'toolCode':
        if (msg.toolId) {
          library.setToolCode(msg.toolId, {
            found: !!msg.found,
            code: msg.code || '',
            integrityValid: !!msg.integrityValid
          });
        }
        break;

      case 'toolsActionResult':
        library.showToolsNotice(!!msg.ok, msg.message || '');
        break;

      case 'logEntry':
        if (msg.entry) {
          logStore.upsertLogEntry(msg.entry);
        }
        break;

      case 'copyResult':
        logStore.showCopyFeedback(!!msg.ok, msg.message || '');
        break;

      case 'skillsList':
        library.setSkillsList(
          msg.skills || [],
          msg.appType || ui.appType,
          msg.enabledCount || 0,
          msg.enabledBytes || 0
        );
        break;

      case 'skillContent':
        if (msg.skillId) {
          library.setSkillContent(msg);
        }
        break;

      case 'skillsActionResult':
        library.showSkillsNotice(!!msg.ok, msg.message || '');
        break;

      case 'sessionNotesUpdated':
        session.setSessionNotes(msg.content || '', !!msg.hasNotes);
        break;
    }
  });
}
