import type { UiTheme } from './models';

export interface ClientCommandsMap {
  ready: void;
  pinSelection: void;
  unpinSelection: void;
  pickFolder: void;
  pickFile: void;
  unlinkFolder: { path?: string };
  toggleFolderContext: { enabled: boolean };
  sendPrompt: {
    prompt: string;
    model: string;
    images: Array<{ dataUrl: string; label: string }>;
  };
  cancelPrompt: void;
  clearHighlight: void;
  undoLastEdit: void;
  newSession: void;
  deleteCurrentSession: void;
  listSessions: void;
  switchSession: { sessionId: string };
  deleteSession: { sessionId: string };
  clearAllSessions: void;
  saveSettings: {
    agyExecutablePath: string;
    timeoutSeconds: number;
    retentionMaxDays: number;
    agySandbox: boolean;
    defaultModel: string;
  };
  selectionChanged: { defaultModel?: string; uiTheme?: UiTheme };
  listTools: void;
  getToolCode: { toolId: string };
  toggleToolEnabled: { toolId: string; enabled: boolean };
  deleteTool: { toolId: string };
  exportTools: void;
  importTools: void;
  restoreSeedTools: void;
  copyText: { text: string };
  contentApprovalDecision: { id: string; decision: 'allow' | 'asText' | 'deny' };
  listSkills: void;
  getSkillContent: { skillId: string };
  toggleSkillEnabled: { skillId: string; enabled: boolean };
  saveCustomSkill: {
    skillId: string | null;
    scope: string;
    displayName: string;
    summary: string;
    content: string;
    enabled: boolean;
  };
  deleteCustomSkill: { skillId: string };
  importSkillFile: void;
  resetDefaultSkills: void;
  getSessionNotes: void;
  saveSessionNotes: { content: string };
  clearSessionNotes: void;
  setupAction: { action: SetupAction };
}

export type SetupAction = 'installAgy' | 'openInstallDocs' | 'login' | 'recheck' | 'logout' | 'switchAccount' | 'focusCheck' | 'cancelAccount' | 'openLoginUrl' | 'quota';

export type ClientCommandType = keyof ClientCommandsMap;
