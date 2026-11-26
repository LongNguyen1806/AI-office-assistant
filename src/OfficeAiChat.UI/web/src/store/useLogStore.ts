import { create } from 'zustand';
import type { ExecutionLogEntry } from '../types/models';

export const MAX_LOG_ENTRIES = 200;
export type LogFilter = 'all' | 'tools' | 'errors';

let copyFeedbackTimer: number | null = null;

interface LogState {
  logs: ExecutionLogEntry[];
  drawerVisible: boolean;
  drawerOpen: boolean;
  filter: LogFilter;
  expandedLogIds: Record<string, boolean>;
  copyFeedback: { ok: boolean; message: string } | null;

  upsertLogEntry: (entry: ExecutionLogEntry) => void;
  clearLogs: () => void;
  setDrawerVisible: (visible: boolean) => void;
  setDrawerOpen: (open: boolean) => void;
  toggleDrawerVisibleFromSettings: () => void;
  setFilter: (filter: LogFilter) => void;
  toggleExpandedLog: (id: string) => void;
  showCopyFeedback: (ok: boolean, message: string) => void;
}

export const useLogStore = create<LogState>((set) => ({
  logs: [],
  drawerVisible: true,
  drawerOpen: false,
  filter: 'all',
  expandedLogIds: {},
  copyFeedback: null,

  upsertLogEntry: (entry) =>
    set((s) => {
      if (!entry || !entry.id) return s;
      const idx = s.logs.findIndex((x) => x && x.id === entry.id);
      if (idx >= 0) {
        const updated = s.logs.slice();
        updated[idx] = { ...updated[idx], ...entry };
        return { logs: updated };
      }
      const nextLogs = [...s.logs, entry];
      let nextExpanded = s.expandedLogIds;
      while (nextLogs.length > MAX_LOG_ENTRIES) {
        const dropped = nextLogs.shift();
        if (dropped?.id && nextExpanded[dropped.id]) {
          nextExpanded = { ...nextExpanded };
          delete nextExpanded[dropped.id];
        }
      }
      return { logs: nextLogs, expandedLogIds: nextExpanded };
    }),

  clearLogs: () => set({ logs: [], expandedLogIds: {} }),

  setDrawerVisible: (drawerVisible) => set({ drawerVisible }),

  setDrawerOpen: (drawerOpen) => set({ drawerOpen }),

  toggleDrawerVisibleFromSettings: () =>
    set((s) => {
      const next = !s.drawerVisible;
      return { drawerVisible: next, drawerOpen: next };
    }),

  setFilter: (filter) => set({ filter }),

  toggleExpandedLog: (id) =>
    set((s) => ({
      expandedLogIds: { ...s.expandedLogIds, [id]: !s.expandedLogIds[id] }
    })),

  showCopyFeedback: (ok, message) => {
    if (copyFeedbackTimer !== null) {
      window.clearTimeout(copyFeedbackTimer);
    }
    set({
      copyFeedback: {
        ok,
        message: message || (ok ? 'Đã sao chép!' : 'Không sao chép được.')
      }
    });
    copyFeedbackTimer = window.setTimeout(() => {
      copyFeedbackTimer = null;
      set({ copyFeedback: null });
    }, 2600);
  }
}));
