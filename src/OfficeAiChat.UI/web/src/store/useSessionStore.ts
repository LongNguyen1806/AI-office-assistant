import { create } from 'zustand';
import type { SessionSummary } from '../types/models';

export interface NoticeMessage {
  ok: boolean;
  message: string;
}

let notesNoticeTimer: number | null = null;

interface SessionState {
  linkedFolderPath: string | null;
  linkedFiles: string[];
  useFolderContext: boolean;
  sessions: SessionSummary[];
  activeSessionId: string | null;
  totalStorageBytes: number;
  sessionNotes: string;
  hasSessionNotes: boolean;
  notesMode: 'view' | 'edit';
  notesNotice: NoticeMessage | null;

  setFolderState: (path?: string | null, files?: string[]) => void;
  setUseFolderContext: (enabled: boolean) => void;
  setSessionsList: (sessions: SessionSummary[], activeSessionId?: string | null, totalBytes?: number) => void;
  setSessionNotes: (content: string, hasNotes: boolean) => void;
  setHasSessionNotes: (hasNotes: boolean) => void;
  setNotesMode: (mode: 'view' | 'edit') => void;
  showNotesNotice: (ok: boolean, message: string) => void;
  hideNotesNotice: () => void;
}

export const useSessionStore = create<SessionState>((set) => ({
  linkedFolderPath: null,
  linkedFiles: [],
  useFolderContext: true,
  sessions: [],
  activeSessionId: null,
  totalStorageBytes: 0,
  sessionNotes: '',
  hasSessionNotes: false,
  notesMode: 'view',
  notesNotice: null,

  setFolderState: (path, files) =>
    set({
      linkedFolderPath: path || null,
      linkedFiles: Array.isArray(files) ? files : []
    }),

  setUseFolderContext: (enabled) => set({ useFolderContext: enabled }),

  setSessionsList: (sessions, activeSessionId, totalBytes) =>
    set({
      sessions: Array.isArray(sessions) ? sessions : [],
      activeSessionId: activeSessionId ?? null,
      totalStorageBytes: totalBytes ?? 0
    }),

  setSessionNotes: (content, hasNotes) =>
    set({
      sessionNotes: content || '',
      hasSessionNotes: Boolean(hasNotes)
    }),

  setHasSessionNotes: (hasNotes) => set({ hasSessionNotes: Boolean(hasNotes) }),

  setNotesMode: (mode) => set({ notesMode: mode }),

  showNotesNotice: (ok, message) => {
    if (notesNoticeTimer !== null) {
      window.clearTimeout(notesNoticeTimer);
    }
    set({ notesNotice: { ok, message } });
    notesNoticeTimer = window.setTimeout(() => {
      notesNoticeTimer = null;
      set({ notesNotice: null });
    }, 3500);
  },

  hideNotesNotice: () => {
    if (notesNoticeTimer !== null) {
      window.clearTimeout(notesNoticeTimer);
      notesNoticeTimer = null;
    }
    set({ notesNotice: null });
  }
}));
