import type {
  AgyModelOption,
  AppSettings,
  ChatMessage,
  ExecutionLogEntry,
  SavedToolSummary,
  SessionSummary,
  SkillSummary,
  UiPinnedSelection
} from './models';

/** One usage limit of the agy account (agy -p "/quota"): window "weekly" | "5h"; resetsAt null = not started. */
export interface QuotaLimit {
  group: string;
  window: string;
  percentRemaining?: number | null;
  resetsAt?: string | null;
}

export type AgySetupState = 'ready' | 'agyMissing' | 'loginRequired';

/** The agy account as last checked by the host (Settings → Tài khoản, the offline notice). */
export type AccountState = 'ready' | 'loginRequired' | 'agyMissing' | 'offline' | 'unknown';

export type HostMessage =
  | {
      type: 'init';
      appType: string;
      settings: AppSettings;
      linkedFolderPath?: string | null;
      linkedFiles: string[];
      messages: ChatMessage[];
      currentPin?: UiPinnedSelection | null;
      hasSessionNotes?: boolean;
    }
  | {
      type: 'pinUpdated';
      pin: UiPinnedSelection | null;
    }
  | {
      type: 'folderUpdated';
      linkedFolderPath?: string | null;
      linkedFiles: string[];
    }
  | {
      type: 'streamChunk';
      delta: string;
    }
  | {
      type: 'streamStatus';
      status: string;
    }
  | {
      type: 'streamComplete';
      fullText: string;
      explanationText: string;
      autoApplied: boolean;
      appliedAction?: string | null;
    }
  | {
      type: 'streamError';
      error: string;
    }
  | {
      type: 'alert';
      message: string;
    }
  | {
      type: 'contentApproval';
      id: string;
      reason: string;
      content: string;
      destination?: string | null;
      where: string;
      canWriteAsText: boolean;
      /** 'original': the AI wants to change the document's original data (Duyệt / Không duyệt). */
      kind?: 'external' | 'original';
    }
  | {
      type: 'contentApprovalClosed';
      id: string;
    }
  | {
      type: 'accountStatus';
      state: AccountState;
      account?: string | null;
      checking: boolean;
      busy?: 'login' | 'logout' | 'switch' | null;
      hint?: string | null;
      loginUrl?: string | null;
    }
  | {
      type: 'quotaStatus';
      limits: QuotaLimit[];
      credits?: string | null;
      upgradeUrl?: string | null;
      fetchedAt?: string | null;
      loading: boolean;
      error?: string | null;
    }
  | {
      type: 'setupStatus';
      state: AgySetupState;
      detail?: string | null;
      installDocsUrl: string;
      checking: boolean;
    }
  | {
      type: 'sessionsList';
      sessions: SessionSummary[];
      activeSessionId?: string | null;
      totalBytes: number;
    }
  | {
      type: 'sessionLoaded';
      linkedFolderPath?: string | null;
      linkedFiles: string[];
      messages: ChatMessage[];
      hasSessionNotes?: boolean;
    }
  | {
      type: 'modelsUpdated';
      models: AgyModelOption[];
      defaultModel?: string | null;
    }
  | {
      type: 'toolsList';
      appType: string;
      tools: SavedToolSummary[];
      libraryDirectory: string;
    }
  | {
      type: 'toolCode';
      toolId: string;
      found: boolean;
      code: string;
      integrityValid: boolean;
    }
  | {
      type: 'toolsActionResult';
      ok: boolean;
      message: string;
    }
  | {
      type: 'logEntry';
      entry: ExecutionLogEntry;
    }
  | {
      type: 'copyResult';
      ok: boolean;
      message: string;
    }
  | {
      type: 'skillsList';
      appType: string;
      skills: SkillSummary[];
      libraryDirectory: string;
      enabledCount: number;
      enabledBytes: number;
    }
  | {
      type: 'skillContent';
      skillId: string;
      found: boolean;
      displayName: string;
      summary: string;
      scope: string;
      isBuiltIn: boolean;
      content: string;
    }
  | {
      type: 'skillsActionResult';
      ok: boolean;
      message: string;
    }
  | {
      type: 'sessionNotesUpdated';
      sessionId: string;
      content: string;
      hasNotes: boolean;
    };
