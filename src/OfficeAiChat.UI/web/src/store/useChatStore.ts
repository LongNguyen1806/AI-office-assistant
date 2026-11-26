import { create } from 'zustand';
import type {
  ChatImageAttachmentSummary,
  ChatMessage,
  EditActionState,
  PendingImage,
  PinTooltipData,
  UiChatItem,
  UiPinnedSelection
} from '../types/models';
import { stripOfficeEdit } from '../utils/markdown';

let nextAiBubbleSeq = 1;

function mapHistoryMessages(messages: ChatMessage[]): UiChatItem[] {
  const result: UiChatItem[] = [];
  for (const m of messages) {
    if (m.role === 'user') {
      result.push({
        id: `usr_${result.length}_${Date.now()}`,
        role: 'user',
        content: m.content || '',
        pinnedSnippet: m.pinnedSnippet ?? null,
        images: m.images ?? null
      });
    } else {
      const hasEdit = /<(?:office_edit|office_script)\b/i.test(m.content || '');
      const cleaned = stripOfficeEdit(m.content || '');
      if (!hasEdit && !cleaned) continue;
      result.push({
        id: `hist_${nextAiBubbleSeq++}`,
        role: 'assistant',
        content: cleaned,
        autoApplied: hasEdit,
        appliedAction: hasEdit ? 'history' : null,
        editActionState: 'pending',
        isStreaming: false
      });
    }
  }
  return result;
}

interface ChatState {
  messages: UiChatItem[];
  isGenerating: boolean;
  activeAiMessageId: string | null;
  currentPin: UiPinnedSelection | null;
  pendingImages: PendingImage[];
  chatInput: string;
  inlineAlert: string | null;
  pinTooltip: PinTooltipData | null;
  scrollForceSeq: number;
  scrollSmartSeq: number;
  focusInputSeq: number;

  setHistoryMessages: (messages: ChatMessage[]) => void;
  appendUserAndStartAi: (
    displayText: string,
    pinnedSnippet: string | null,
    images: ChatImageAttachmentSummary[]
  ) => string;
  setStreamingContent: (rawText: string) => void;
  setStreamStatus: (statusText: string, startedAt?: number) => void;
  finalizeAiMessage: (
    explanationText: string,
    autoApplied: boolean,
    appliedAction?: string | null
  ) => void;
  clearActiveAiMessage: (preservePartial: boolean, rawPartial: string) => void;
  setEditActionState: (messageId: string, state: EditActionState) => void;
  setGenerating: (busy: boolean) => void;
  setCurrentPin: (pin: UiPinnedSelection | null) => void;
  addPendingImages: (imgs: PendingImage[]) => void;
  removePendingImage: (id: string) => void;
  clearPendingImages: () => void;
  setChatInput: (val: string) => void;
  insertMention: (fileName: string) => void;
  requestFocusInput: () => void;
  showAlert: (msg: string) => void;
  hideAlert: () => void;
  setPinTooltip: (tooltip: PinTooltipData | null) => void;
}

export const useChatStore = create<ChatState>((set) => ({
  messages: [],
  isGenerating: false,
  activeAiMessageId: null,
  currentPin: null,
  pendingImages: [],
  chatInput: '',
  inlineAlert: null,
  pinTooltip: null,
  scrollForceSeq: 0,
  scrollSmartSeq: 0,
  focusInputSeq: 0,

  setHistoryMessages: (messages) =>
    set((s) => ({
      messages: mapHistoryMessages(messages),
      scrollForceSeq: s.scrollForceSeq + 1
    })),

  appendUserAndStartAi: (displayText, pinnedSnippet, images) => {
    const aiId = `ai_${Date.now()}_${nextAiBubbleSeq++}`;
    const userItem: UiChatItem = {
      id: `usr_${Date.now()}_${nextAiBubbleSeq}`,
      role: 'user',
      content: displayText,
      pinnedSnippet,
      images
    };
    const aiItem: UiChatItem = {
      id: aiId,
      role: 'assistant',
      content: '',
      isStreaming: true,
      editActionState: 'pending'
    };
    set((s) => ({
      messages: [...s.messages, userItem, aiItem],
      activeAiMessageId: aiId,
      isGenerating: true,
      pendingImages: [],
      chatInput: '',
      inlineAlert: null,
      scrollForceSeq: s.scrollForceSeq + 1
    }));
    return aiId;
  },

  setStreamingContent: (rawText) =>
    set((s) => {
      if (!s.activeAiMessageId) return s;
      const idx = s.messages.findIndex((m) => m.id === s.activeAiMessageId);
      if (idx < 0) return s;
      const updated = s.messages.slice();
      updated[idx] = { ...updated[idx], content: rawText };
      return {
        messages: updated,
        scrollSmartSeq: s.scrollSmartSeq + 1
      };
    }),

  setStreamStatus: (statusText, startedAt) =>
    set((s) => {
      if (!s.activeAiMessageId) return s;
      const idx = s.messages.findIndex((m) => m.id === s.activeAiMessageId);
      if (idx < 0) return s;
      const updated = s.messages.slice();
      const prev = updated[idx];
      updated[idx] = {
        ...prev,
        streamStatusText: statusText,
        streamStatusStartedAt: statusText
          ? startedAt ?? prev.streamStatusStartedAt ?? Date.now()
          : undefined
      };
      return {
        messages: updated,
        scrollSmartSeq: statusText ? s.scrollSmartSeq + 1 : s.scrollSmartSeq
      };
    }),

  finalizeAiMessage: (explanationText, autoApplied, appliedAction) =>
    set((s) => {
      if (!s.activeAiMessageId) {
        return { isGenerating: false };
      }
      const idx = s.messages.findIndex((m) => m.id === s.activeAiMessageId);
      if (idx < 0) {
        return { isGenerating: false, activeAiMessageId: null };
      }
      const updated = s.messages.slice();
      updated[idx] = {
        ...updated[idx],
        content: explanationText,
        autoApplied,
        appliedAction: appliedAction ?? null,
        editActionState: 'pending',
        isStreaming: false,
        streamStatusText: undefined,
        streamStatusStartedAt: undefined
      };
      return {
        messages: updated,
        activeAiMessageId: null,
        isGenerating: false,
        scrollForceSeq: s.scrollForceSeq + 1
      };
    }),

  clearActiveAiMessage: (preservePartial, rawPartial) =>
    set((s) => {
      if (!s.activeAiMessageId) {
        return { isGenerating: false };
      }
      const cleaned = stripOfficeEdit(rawPartial || '');
      if (preservePartial && cleaned) {
        const idx = s.messages.findIndex((m) => m.id === s.activeAiMessageId);
        if (idx >= 0) {
          const updated = s.messages.slice();
          updated[idx] = {
            ...updated[idx],
            content: cleaned,
            autoApplied: false,
            appliedAction: null,
            isStreaming: false,
            streamStatusText: undefined,
            streamStatusStartedAt: undefined
          };
          return {
            messages: updated,
            activeAiMessageId: null,
            isGenerating: false,
            scrollForceSeq: s.scrollForceSeq + 1
          };
        }
      }
      return {
        messages: s.messages.filter((m) => m.id !== s.activeAiMessageId),
        activeAiMessageId: null,
        isGenerating: false
      };
    }),

  setEditActionState: (messageId, editActionState) =>
    set((s) => ({
      messages: s.messages.map((m) => (m.id === messageId ? { ...m, editActionState } : m))
    })),

  setGenerating: (busy) => set({ isGenerating: busy }),

  setCurrentPin: (pin) =>
    set((s) => ({
      currentPin: pin,
      focusInputSeq: pin ? s.focusInputSeq + 1 : s.focusInputSeq
    })),

  addPendingImages: (imgs) =>
    set((s) => ({
      pendingImages: [...s.pendingImages, ...imgs]
    })),

  removePendingImage: (id) =>
    set((s) => ({
      pendingImages: s.pendingImages.filter((img) => img.id !== id)
    })),

  clearPendingImages: () => set({ pendingImages: [] }),

  setChatInput: (val) => set({ chatInput: val }),

  insertMention: (fileName) =>
    set((s) => {
      const val = s.chatInput;
      const atIdx = val.lastIndexOf('@');
      const nextVal =
        atIdx >= 0 && !val.slice(atIdx).includes(' ')
          ? val.slice(0, atIdx) + '@' + fileName + ' '
          : (val ? val + ' ' : '') + '@' + fileName + ' ';
      return {
        chatInput: nextVal,
        focusInputSeq: s.focusInputSeq + 1
      };
    }),

  requestFocusInput: () => set((s) => ({ focusInputSeq: s.focusInputSeq + 1 })),

  showAlert: (msg) => set({ inlineAlert: msg || null }),

  hideAlert: () => set({ inlineAlert: null }),

  setPinTooltip: (pinTooltip) => set({ pinTooltip })
}));
