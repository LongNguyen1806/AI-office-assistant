export type ActiveModal = 'settings' | 'history' | 'skills' | 'tools' | 'notes' | null;

export interface ChatImageAttachmentSummary {
  label: string;
  mimeType: string;
  thumbnailDataUrl?: string | null;
  width?: number;
  height?: number;
}

export interface ChatMessage {
  role: string;
  content: string;
  timestamp: string;
  pinnedSnippet?: string | null;
  images?: ChatImageAttachmentSummary[] | null;
}

export interface UiPinnedSelection {
  pinId: string;
  appType: string;
  text: string;
  locationLabel: string;
  wordCount: number;
  formatSummary?: string | null;
  images?: ChatImageAttachmentSummary[] | null;
}

export interface AppSettings {
  agyExecutablePath: string;
  defaultModel: string;
  defaultEffort: string;
  timeoutSeconds: number;
  retentionMaxDays: number;
  retentionMaxSessions: number;
  maxUiMessages: number;
  maxStoredMessagesPerSession: number;
  agySandbox: boolean;
  useAgentTools: boolean;
  uiTheme?: UiTheme;
}

export type UiTheme = 'dark' | 'light';

export interface SessionSummary {
  id: string;
  documentPath: string;
  appType: string;
  lastUpdatedAt: string;
  messageCount: number;
  sizeBytes: number;
}

export interface AgyModelOption {
  id: string;
  displayName: string;
}

export interface ToolParameterSpec {
  name: string;
  type: string;
  description: string;
  required: boolean;
  defaultValue?: unknown;
}

export type ToolLifecycleStatus = 'CANDIDATE' | 'VERIFIED' | 'PINNED' | 'DISABLED';

export interface SavedToolSummary {
  toolId: string;
  appType: string;
  name: string;
  description: string;
  tags: string[];
  kind: 'read_query' | 'write_script' | 'python_script' | string;
  parametersSchema: ToolParameterSpec[];
  sampleArgs: Record<string, unknown>;
  reuseRationale: string;
  version: number;
  status: ToolLifecycleStatus | string;
  useCount: number;
  successCount: number;
  failCount: number;
  sha256: string;
  savedBy: string;
  updatedAtUtc: string;
  lastUsedAtUtc?: string | null;
  integrityValid: boolean;
}

export interface CachedToolCode {
  found: boolean;
  code: string;
  integrityValid: boolean;
}

export interface SkillSummary {
  skillId: string;
  scope: string;
  tier: 'core' | 'optional' | 'custom' | string;
  enabled: boolean;
  defaultEnabled: boolean;
  isBuiltIn: boolean;
  displayName: string;
  summary: string;
  contentBytes: number;
}

export interface SkillContentPayload {
  skillId: string;
  found: boolean;
  displayName: string;
  summary: string;
  scope: string;
  isBuiltIn: boolean;
  content: string;
}

export interface ExecutionLogEntry {
  id: string;
  timestampUtc: string;
  level: 'info' | 'running' | 'success' | 'warn' | 'error' | string;
  category: 'turn' | 'mcp' | 'agent' | 'script' | 'system' | string;
  toolName: string;
  summary: string;
  durationMs?: number | null;
  inputDetail?: string | null;
  outputDetail?: string | null;
}

export interface PendingImage {
  id: string;
  dataUrl: string;
  label: string;
}

export type EditActionState = 'pending' | 'cleared' | 'undone';

export interface UiChatItem {
  id: string;
  role: 'user' | 'assistant';
  content: string;
  pinnedSnippet?: string | null;
  images?: ChatImageAttachmentSummary[] | null;
  autoApplied?: boolean;
  appliedAction?: string | null;
  editActionState?: EditActionState;
  isStreaming?: boolean;
  streamStatusText?: string;
  streamStatusStartedAt?: number;
}

export interface PinTooltipData {
  fullText: string;
  heading: string;
  images: ChatImageAttachmentSummary[];
  anchorRect: {
    top: number;
    bottom: number;
    left: number;
    width: number;
    height: number;
  };
}
