import { LoaderCircle } from 'lucide-react';
import { useUiStore } from '../../store/useUiStore';
import type { QuotaLimit } from '../../types/hostMessages';

/** Which quota group a model belongs to (agy groups "Gemini Models" and "Claude and GPT models"). */
export function quotaGroupMatches(group: string, modelText: string): boolean {
  const g = group.toLowerCase();
  const m = modelText.toLowerCase();
  if (g.includes('gemini')) return m.includes('gemini') || m.includes('orchestrator');
  if (g.includes('claude') || g.includes('gpt')) return /claude|gpt|opus|sonnet|haiku|o\d/.test(m);
  return false;
}

const WINDOW_LABEL: Record<string, string> = { weekly: 'Tuần', '5h': '5 giờ', daily: 'Ngày' };

function resetText(iso?: string | null): string {
  if (!iso) return 'chưa dùng';
  const d = new Date(iso);
  if (Number.isNaN(d.getTime())) return '';
  const now = new Date();
  const time = d.toLocaleTimeString('vi-VN', { hour: '2-digit', minute: '2-digit' });
  if (d.toDateString() === now.toDateString()) return `đặt lại ${time}`;
  const day = d.toLocaleDateString('vi-VN', { weekday: 'short', day: '2-digit', month: '2-digit' });
  return `đặt lại ${time} ${day}`;
}

function level(percent: number): 'ok' | 'warn' | 'err' {
  if (percent <= 10) return 'err';
  if (percent <= 30) return 'warn';
  return 'ok';
}

/** Groups in agy's order, each with its windows. */
function grouped(limits: QuotaLimit[]): { group: string; windows: QuotaLimit[] }[] {
  const out: { group: string; windows: QuotaLimit[] }[] = [];
  for (const l of limits) {
    let g = out.find((x) => x.group === l.group);
    if (!g) out.push((g = { group: l.group, windows: [] }));
    g.windows.push(l);
  }
  return out;
}

/**
 * The agy account's usage limits as bars: one row per model group, one bar per window (week / 5 hours), the
 * percentage left and when it resets. The group of the selected model is marked. Data comes from the host
 * (agy -p "/quota"), fetched when this is shown, after each turn and on account change — no refresh button.
 */
export function QuotaBars({ selectedModelText, compact = false }: { selectedModelText?: string; compact?: boolean }) {
  const quota = useUiStore((s) => s.quotaStatus);
  const groups = grouped(quota?.limits ?? []);

  return (
    <div className={'quota' + (compact ? ' compact' : '')} aria-label="Hạn mức tài khoản">
      <div className="quota-head">
        <span className="quota-title">Hạn mức còn lại</span>
        {quota?.loading && <LoaderCircle size={12} className="spin quota-spin" aria-label="Đang cập nhật" />}
        {quota?.credits != null && quota.credits !== '' && (
          <span className="quota-credits" title="AI Credits còn lại">Credits: {quota.credits}</span>
        )}
      </div>

      {groups.length === 0 ? (
        <div className="quota-empty">{quota?.error ?? (quota?.loading ? 'Đang lấy hạn mức…' : 'Chưa có dữ liệu hạn mức.')}</div>
      ) : (
        groups.map(({ group, windows }) => {
          const active = !!selectedModelText && quotaGroupMatches(group, selectedModelText);
          return (
            <div key={group} className={'quota-group' + (active ? ' active' : '')}>
              <div className="quota-group-name">
                {group}
                {active && <span className="quota-tag">đang dùng</span>}
              </div>
              {windows.map((w) => {
                const pct = Math.max(0, Math.min(100, w.percentRemaining ?? 0));
                return (
                  <div key={w.window} className="quota-row" title={`${WINDOW_LABEL[w.window] ?? w.window}: còn ${pct}% · ${resetText(w.resetsAt)}`}>
                    <span className="quota-win">{WINDOW_LABEL[w.window] ?? w.window}</span>
                    <span className="quota-track" role="meter" aria-valuemin={0} aria-valuemax={100} aria-valuenow={pct}>
                      <span className={'quota-fill ' + level(pct)} style={{ width: `${pct}%` }} />
                    </span>
                    <span className={'quota-pct ' + level(pct)}>{pct}%</span>
                    {!compact && <span className="quota-reset">{resetText(w.resetsAt)}</span>}
                  </div>
                );
              })}
            </div>
          );
        })
      )}
      {quota?.error && groups.length > 0 && <div className="quota-empty">{quota.error}</div>}
    </div>
  );
}

/** The lowest window of the selected model's group (null when unknown). */
export function selectedGroupLowest(limits: QuotaLimit[], modelText: string): QuotaLimit | null {
  let lowest: QuotaLimit | null = null;
  for (const l of limits) {
    if (!quotaGroupMatches(l.group, modelText) || l.percentRemaining == null) continue;
    if (!lowest || (l.percentRemaining ?? 100) < (lowest.percentRemaining ?? 100)) lowest = l;
  }
  return lowest;
}

export { resetText as quotaResetText, WINDOW_LABEL as QUOTA_WINDOW_LABEL };
