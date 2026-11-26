import type { ExecutionLogEntry } from '../types/models';
import { hasWebViewBridge, postToHost } from '../bridge/hostBridge';

export function formatLogClock(tsUtc?: string | null): string {
  if (!tsUtc) return '--:--:--';
  const d = new Date(tsUtc);
  if (Number.isNaN(d.getTime())) return '--:--:--';
  const pad = (n: number, w = 2) => String(n).padStart(w, '0');
  return `${pad(d.getHours())}:${pad(d.getMinutes())}:${pad(d.getSeconds())}`;
}

export function formatLogClockFull(tsUtc?: string | null): string {
  if (!tsUtc) return '--:--:--.---';
  const d = new Date(tsUtc);
  if (Number.isNaN(d.getTime())) return String(tsUtc);
  const pad = (n: number, w = 2) => String(n).padStart(w, '0');
  return `${pad(d.getHours())}:${pad(d.getMinutes())}:${pad(d.getSeconds())}.${pad(d.getMilliseconds(), 3)}`;
}

export function formatLogDuration(ms?: number | null): string {
  if (ms === null || ms === undefined || Number.isNaN(Number(ms))) return '';
  const val = Number(ms);
  return val >= 1000 ? `${(val / 1000).toFixed(2)}s` : `${val}ms`;
}

export function buildSingleLogText(entry: ExecutionLogEntry): string {
  const dur = formatLogDuration(entry.durationMs);
  const lines = [
    `[${formatLogClockFull(entry.timestampUtc)}] [${String(entry.level || 'info').toUpperCase()}] [${entry.category || 'system'}] ${entry.toolName || ''}${dur ? ' (' + dur + ')' : ''}: ${entry.summary || ''}`
  ];
  if (entry.inputDetail) {
    lines.push('  Input / Code:');
    lines.push(String(entry.inputDetail).split('\n').map((l) => '    ' + l).join('\n'));
  }
  if (entry.outputDetail) {
    lines.push('  Output / Lỗi:');
    lines.push(String(entry.outputDetail).split('\n').map((l) => '    ' + l).join('\n'));
  }
  return lines.join('\n');
}

export function buildDiagnosticLogText(logs: ExecutionLogEntry[], appType: string, model: string): string {
  const errCount = logs.filter((l) => l.level === 'error').length;
  const header = [
    '=== Office AI Diagnostic Log ===',
    `App: ${appType || 'Word'} | Model: ${model} | Time: ${new Date().toLocaleString()}`,
    `Steps: ${logs.length} | Errors: ${errCount}`,
    '================================'
  ].join('\n');
  if (!logs.length) {
    return header + '\n(Chưa có bước chạy nào được ghi nhận.)';
  }
  return header + '\n' + logs.map(buildSingleLogText).join('\n\n');
}

export function copyDiagnosticText(
  text: string,
  onResult: (ok: boolean, message: string) => void
): void {
  if (hasWebViewBridge()) {
    postToHost('copyText', { text });
    return;
  }
  if (navigator.clipboard && typeof navigator.clipboard.writeText === 'function') {
    navigator.clipboard
      .writeText(text)
      .then(() => onResult(true, 'Đã sao chép nhật ký.'))
      .catch((err) => onResult(false, 'Không copy được: ' + String(err)));
    return;
  }
  onResult(false, 'Clipboard không khả dụng.');
}
