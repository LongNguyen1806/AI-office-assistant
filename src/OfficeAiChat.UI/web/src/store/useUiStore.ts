import { create } from 'zustand';
import type { ActiveModal, AgyModelOption, AppSettings, UiTheme } from '../types/models';
import type { AccountState, AgySetupState, QuotaLimit } from '../types/hostMessages';

/** A question to the user: content the AI wants to write would make Office reach outside the document. */
export interface ContentApproval {
  id: string;
  reason: string;
  content: string;
  destination?: string | null;
  where: string;
  canWriteAsText: boolean;
  kind: 'external' | 'original';
}

export interface AccountStatus {
  state: AccountState;
  account?: string | null;
  checking: boolean;
  busy?: 'login' | 'logout' | 'switch' | null;
  hint?: string | null;
  loginUrl?: string | null;
}

export interface QuotaStatus {
  limits: QuotaLimit[];
  credits?: string | null;
  upgradeUrl?: string | null;
  fetchedAt?: string | null;
  loading: boolean;
  error?: string | null;
}

export interface SetupStatus {
  state: AgySetupState;
  detail?: string | null;
  installDocsUrl: string;
  checking: boolean;
}

const DEFAULT_SETTINGS: AppSettings = {
  agyExecutablePath: '',
  defaultModel: 'gemini-4-hydrogen-medium',
  defaultEffort: '',
  timeoutSeconds: 300,
  retentionMaxDays: 30,
  retentionMaxSessions: 20,
  maxUiMessages: 50,
  maxStoredMessagesPerSession: 200,
  agySandbox: false,
  useAgentTools: true,
  uiTheme: 'dark'
};

const THEME_CACHE_KEY = 'officeai-theme';

/** Applies the theme to <html> (tokens live on :root) and caches it so the next start paints in it at once. */
export function applyThemeToDocument(theme: UiTheme): void {
  document.documentElement.dataset.theme = theme;
  try {
    localStorage.setItem(THEME_CACHE_KEY, theme);
  } catch {
    /* storage unavailable */
  }
}

export function readCachedTheme(): UiTheme {
  try {
    return localStorage.getItem(THEME_CACHE_KEY) === 'light' ? 'light' : 'dark';
  } catch {
    return 'dark';
  }
}

interface UiState {
  appType: string;
  settings: AppSettings;
  selectedModel: string;
  discoveredModels: AgyModelOption[];
  activeModal: ActiveModal;
  setupStatus: SetupStatus | null;
  accountStatus: AccountStatus | null;
  quotaStatus: QuotaStatus | null;
  theme: UiTheme;
  contentApprovals: ContentApproval[];

  setAppType: (appType: string) => void;
  applySettings: (settings?: Partial<AppSettings> | null) => void;
  setSelectedModel: (model: string) => void;
  mergeDiscoveredModels: (models: AgyModelOption[]) => void;
  openModal: (modal: ActiveModal) => void;
  closeModal: () => void;
  setSetupStatus: (status: SetupStatus | null) => void;
  setAccountStatus: (status: AccountStatus | null) => void;
  setQuotaStatus: (status: QuotaStatus | null) => void;
  addContentApproval: (approval: ContentApproval) => void;
  removeContentApproval: (id: string) => void;
  setTheme: (theme: UiTheme) => void;
}

export const useUiStore = create<UiState>((set) => ({
  appType: 'Word',
  settings: DEFAULT_SETTINGS,
  selectedModel: DEFAULT_SETTINGS.defaultModel,
  discoveredModels: [],
  activeModal: null,
  setupStatus: null,
  accountStatus: null,
  quotaStatus: null,
  theme: readCachedTheme(),
  contentApprovals: [],

  setAppType: (appType) => set({ appType: appType || 'Word' }),

  applySettings: (incoming) =>
    set((s) => {
      if (!incoming) return s;
      const merged: AppSettings = { ...s.settings, ...incoming };
      const theme: UiTheme = incoming.uiTheme === 'light' ? 'light' : incoming.uiTheme === 'dark' ? 'dark' : s.theme;
      applyThemeToDocument(theme);
      return {
        settings: merged,
        theme,
        selectedModel: incoming.defaultModel || s.selectedModel
      };
    }),

  setSelectedModel: (selectedModel) =>
    set((s) => ({
      selectedModel,
      settings: { ...s.settings, defaultModel: selectedModel }
    })),

  mergeDiscoveredModels: (models) =>
    set({
      discoveredModels: Array.isArray(models) ? models.filter((m) => m && m.id) : []
    }),

  openModal: (activeModal) => set({ activeModal }),

  closeModal: () => set({ activeModal: null }),

  setSetupStatus: (setupStatus) => set({ setupStatus }),
  setAccountStatus: (accountStatus) => set({ accountStatus }),
  setQuotaStatus: (quotaStatus) => set({ quotaStatus }),

  addContentApproval: (approval) =>
    set((s) => ({ contentApprovals: [...s.contentApprovals.filter((a) => a.id !== approval.id), approval] })),

  removeContentApproval: (id) => set((s) => ({ contentApprovals: s.contentApprovals.filter((a) => a.id !== id) })),

  setTheme: (theme) =>
    set((s) => {
      applyThemeToDocument(theme);
      return { theme, settings: { ...s.settings, uiTheme: theme } };
    })
}));
