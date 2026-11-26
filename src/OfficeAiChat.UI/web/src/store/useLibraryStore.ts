import { create } from 'zustand';
import type {
  CachedToolCode,
  SavedToolSummary,
  SkillContentPayload,
  SkillSummary
} from '../types/models';
import type { NoticeMessage } from './useSessionStore';

export type SkillsFilter = 'all' | 'enabled' | 'core' | 'optional';
export type ToolsFilter = 'all' | 'VERIFIED' | 'CANDIDATE' | 'DISABLED';

let skillsNoticeTimer: number | null = null;
let toolsNoticeTimer: number | null = null;

interface LibraryState {
  skills: SkillSummary[];
  skillsAppType: string;
  skillsEnabledCount: number;
  skillsEnabledBytes: number;
  skillsFilter: SkillsFilter;
  skillsSearch: string;
  skillContents: Record<string, SkillContentPayload>;
  openSkillIds: Record<string, boolean>;
  skillsNotice: NoticeMessage | null;
  pendingEditSkillId: string | null;

  tools: SavedToolSummary[];
  toolsAppType: string;
  toolsFilter: ToolsFilter;
  toolsSearch: string;
  toolCodes: Record<string, CachedToolCode>;
  openCodeToolIds: Record<string, boolean>;
  toolsNotice: NoticeMessage | null;

  setSkillsList: (skills: SkillSummary[], appType: string, enabledCount: number, enabledBytes: number) => void;
  setSkillsFilter: (filter: SkillsFilter) => void;
  setSkillsSearch: (q: string) => void;
  toggleSkillPreview: (skillId: string) => boolean;
  setSkillContent: (payload: SkillContentPayload) => void;
  removeCachedSkill: (skillId: string) => void;
  setPendingEditSkillId: (skillId: string | null) => void;
  showSkillsNotice: (ok: boolean, message: string) => void;
  hideSkillsNotice: () => void;

  setToolsList: (tools: SavedToolSummary[], appType: string) => void;
  setToolsFilter: (filter: ToolsFilter) => void;
  setToolsSearch: (q: string) => void;
  toggleToolCodePreview: (toolId: string) => boolean;
  setToolCode: (toolId: string, code: CachedToolCode) => void;
  removeCachedTool: (toolId: string) => void;
  showToolsNotice: (ok: boolean, message: string) => void;
  hideToolsNotice: () => void;
}

export const useLibraryStore = create<LibraryState>((set, get) => ({
  skills: [],
  skillsAppType: 'Word',
  skillsEnabledCount: 0,
  skillsEnabledBytes: 0,
  skillsFilter: 'all',
  skillsSearch: '',
  skillContents: {},
  openSkillIds: {},
  skillsNotice: null,
  pendingEditSkillId: null,

  tools: [],
  toolsAppType: 'Word',
  toolsFilter: 'all',
  toolsSearch: '',
  toolCodes: {},
  openCodeToolIds: {},
  toolsNotice: null,

  setSkillsList: (skills, appType, enabledCount, enabledBytes) =>
    set((s) => ({
      skills: Array.isArray(skills) ? skills : [],
      skillsAppType: appType || s.skillsAppType,
      skillsEnabledCount: enabledCount || 0,
      skillsEnabledBytes: enabledBytes || 0
    })),

  setSkillsFilter: (skillsFilter) => set({ skillsFilter }),

  setSkillsSearch: (skillsSearch) => set({ skillsSearch }),

  toggleSkillPreview: (skillId) => {
    const nextOpen = !get().openSkillIds[skillId];
    set((s) => ({
      openSkillIds: { ...s.openSkillIds, [skillId]: nextOpen }
    }));
    return nextOpen;
  },

  setSkillContent: (payload) =>
    set((s) => ({
      skillContents: { ...s.skillContents, [payload.skillId]: payload }
    })),

  removeCachedSkill: (skillId) =>
    set((s) => {
      const nextOpen = { ...s.openSkillIds };
      const nextContents = { ...s.skillContents };
      delete nextOpen[skillId];
      delete nextContents[skillId];
      return { openSkillIds: nextOpen, skillContents: nextContents };
    }),

  setPendingEditSkillId: (pendingEditSkillId) => set({ pendingEditSkillId }),

  showSkillsNotice: (ok, message) => {
    if (skillsNoticeTimer !== null) {
      window.clearTimeout(skillsNoticeTimer);
    }
    set({ skillsNotice: { ok, message } });
    skillsNoticeTimer = window.setTimeout(() => {
      skillsNoticeTimer = null;
      set({ skillsNotice: null });
    }, 4000);
  },

  hideSkillsNotice: () => {
    if (skillsNoticeTimer !== null) {
      window.clearTimeout(skillsNoticeTimer);
      skillsNoticeTimer = null;
    }
    set({ skillsNotice: null });
  },

  setToolsList: (tools, appType) =>
    set((s) => ({
      tools: Array.isArray(tools) ? tools : [],
      toolsAppType: appType || s.toolsAppType
    })),

  setToolsFilter: (toolsFilter) => set({ toolsFilter }),

  setToolsSearch: (toolsSearch) => set({ toolsSearch }),

  toggleToolCodePreview: (toolId) => {
    const nextOpen = !get().openCodeToolIds[toolId];
    set((s) => ({
      openCodeToolIds: { ...s.openCodeToolIds, [toolId]: nextOpen }
    }));
    return nextOpen;
  },

  setToolCode: (toolId, code) =>
    set((s) => ({
      toolCodes: { ...s.toolCodes, [toolId]: code }
    })),

  removeCachedTool: (toolId) =>
    set((s) => {
      const nextOpen = { ...s.openCodeToolIds };
      const nextCodes = { ...s.toolCodes };
      delete nextOpen[toolId];
      delete nextCodes[toolId];
      return { openCodeToolIds: nextOpen, toolCodes: nextCodes };
    }),

  showToolsNotice: (ok, message) => {
    if (toolsNoticeTimer !== null) {
      window.clearTimeout(toolsNoticeTimer);
    }
    set({ toolsNotice: { ok, message } });
    toolsNoticeTimer = window.setTimeout(() => {
      toolsNoticeTimer = null;
      set({ toolsNotice: null });
    }, 6000);
  },

  hideToolsNotice: () => {
    if (toolsNoticeTimer !== null) {
      window.clearTimeout(toolsNoticeTimer);
      toolsNoticeTimer = null;
    }
    set({ toolsNotice: null });
  }
}));
