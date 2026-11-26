import type { ExecutionLogEntry } from '../types/models';

export type TurnState = 'idle' | 'running' | 'done' | 'failed';

export interface TurnStatus {
  state: TurnState;
  /** Short status line for the log bar. */
  label: string;
  detail: string;
  /** Log entries of the latest turn (start to end). */
  steps: number;
  durationMs: number | null;
}

const isTurnStart = (l: ExecutionLogEntry) => l.category === 'turn' && (l.summary || '').startsWith('Bắt đầu lượt');

/**
 * Status of the LATEST turn, not of single steps: a tool error the agent recovered from inside a turn that then
 * finished is still "Hoàn tất" (green). Only a turn that really failed — agy/network error, timeout, stopped —
 * is red. The log list below keeps every step (errors included) unchanged for developers.
 */
export function summarizeTurn(logs: ExecutionLogEntry[], isGenerating: boolean): TurnStatus {
  let startIdx = -1;
  for (let i = logs.length - 1; i >= 0; i--) {
    if (isTurnStart(logs[i])) {
      startIdx = i;
      break;
    }
  }

  const turn = startIdx >= 0 ? logs.slice(startIdx) : logs;
  const running = [...turn].reverse().find((l) => l.level === 'running');

  if (isGenerating || running) {
    const current = running ?? turn[turn.length - 1];
    return {
      state: 'running',
      label: 'Đang chạy',
      detail: current ? current.summary || current.toolName : 'đang chuẩn bị…',
      steps: turn.length,
      durationMs: null
    };
  }

  if (logs.length === 0) {
    return { state: 'idle', label: 'Nhật ký AI', detail: 'Sẵn sàng', steps: 0, durationMs: null };
  }

  const finished = turn.find((l) => l.category === 'turn' && l.level === 'success');
  if (finished) {
    return { state: 'done', label: 'Hoàn tất', detail: '', steps: turn.length, durationMs: finished.durationMs ?? null };
  }

  // The turn ended without its success line: a turn-level failure (or a host/agy error that stopped it).
  const failure = [...turn]
    .reverse()
    .find((l) => (l.category === 'turn' || l.category === 'system') && (l.level === 'error' || l.level === 'warn'));
  if (failure) {
    return {
      state: 'failed',
      label: 'Lỗi',
      detail: failure.summary || 'lượt không hoàn thành',
      steps: turn.length,
      durationMs: failure.durationMs ?? null
    };
  }

  // Older flows without turn markers: done unless a step failed and nothing came after it.
  return { state: 'done', label: 'Hoàn tất', detail: '', steps: turn.length, durationMs: null };
}
