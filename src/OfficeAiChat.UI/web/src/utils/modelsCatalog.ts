import type { AgyModelOption } from '../types/models';

export interface ModelGroup {
  label: string;
  options: AgyModelOption[];
  isDynamic?: boolean;
}

export const DEFAULT_MODEL_GROUPS: ModelGroup[] = [
  {
    label: 'Gemini 4 Argon & Orchestrator',
    options: [
      { id: 'gemini-pro-orchestrator-g1-pro', displayName: 'Orchestrator (Argon)' },
      { id: 'gemini-4-argon-high', displayName: 'Gemini 4 Argon (High)' },
      { id: 'gemini-4-argon-medium', displayName: 'Gemini 4 Argon (Medium)' },
      { id: 'gemini-4-argon-low', displayName: 'Gemini 4 Argon (Low)' }
    ]
  },
  {
    label: 'Gemini 4 Hydrogen',
    options: [
      { id: 'gemini-4-hydrogen-xhigh', displayName: 'Gemini 4 Hydrogen (XHigh)' },
      { id: 'gemini-4-hydrogen-high', displayName: 'Gemini 4 Hydrogen (High)' },
      { id: 'gemini-4-hydrogen-medium', displayName: 'Gemini 4 Hydrogen (Medium)' },
      { id: 'gemini-4-hydrogen-low', displayName: 'Gemini 4 Hydrogen (Low)' }
    ]
  },
  {
    label: 'Claude 5.5',
    options: [
      { id: 'claude-opus-5-5-high', displayName: 'Claude Opus 5.5 (High)' },
      { id: 'claude-opus-5-5-medium', displayName: 'Claude Opus 5.5 (Medium)' },
      { id: 'claude-opus-5-5-low', displayName: 'Claude Opus 5.5 (Low)' },
      { id: 'claude-sonnet-5-5-high', displayName: 'Claude Sonnet 5.5 (High)' },
      { id: 'claude-sonnet-5-5-medium', displayName: 'Claude Sonnet 5.5 (Medium)' },
      { id: 'claude-sonnet-5-5-low', displayName: 'Claude Sonnet 5.5 (Low)' }
    ]
  },
  {
    label: 'Khác',
    options: [{ id: 'gpt-oss-120b-medium', displayName: 'GPT-OSS 120B (Medium)' }]
  }
];

export function buildMergedModelGroups(
  discovered: AgyModelOption[],
  selectedModel?: string
): ModelGroup[] {
  const discoveredById = new Map<string, string>();
  discovered.forEach((m) => {
    if (m?.id) {
      discoveredById.set(m.id, m.displayName || m.id);
    }
  });

  // agy's live list wins: built-in entries it no longer offers (retired models) are hidden.
  const live = discoveredById.size > 0;
  const knownIds = new Set<string>();
  const groups: ModelGroup[] = DEFAULT_MODEL_GROUPS.map((g) => ({
    label: g.label,
    options: g.options
      .filter((opt) => !live || discoveredById.has(opt.id))
      .map((opt) => {
        knownIds.add(opt.id);
        return {
          id: opt.id,
          displayName: discoveredById.get(opt.id) || opt.displayName
        };
      })
  })).filter((g) => g.options.length > 0);

  const extraOptions: AgyModelOption[] = [];
  discovered.forEach((m) => {
    if (m?.id && !knownIds.has(m.id)) {
      knownIds.add(m.id);
      extraOptions.push({ id: m.id, displayName: m.displayName || m.id });
    }
  });

  if (!live && selectedModel && !knownIds.has(selectedModel)) {
    extraOptions.push({ id: selectedModel, displayName: selectedModel });
  }

  if (extraOptions.length > 0) {
    groups.push({
      label: live ? 'Model mới' : 'Model phát hiện thêm',
      options: extraOptions,
      isDynamic: true
    });
  }

  return groups;
}
