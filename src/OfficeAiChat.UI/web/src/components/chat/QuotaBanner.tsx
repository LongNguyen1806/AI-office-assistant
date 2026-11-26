import { Gauge } from 'lucide-react';
import { useUiStore } from '../../store/useUiStore';
import { QUOTA_WINDOW_LABEL, quotaResetText, selectedGroupLowest } from '../quota/QuotaBars';

/**
 * Warns above the chat when the selected model's group has 10 % or less left (in any window), so the user can
 * switch model before a turn fails. Data refreshes after every turn; nothing is polled.
 */
export function QuotaBanner() {
  const quota = useUiStore((s) => s.quotaStatus);
  const selectedModel = useUiStore((s) => s.selectedModel);
  const lowest = quota ? selectedGroupLowest(quota.limits, selectedModel) : null;
  if (!lowest || (lowest.percentRemaining ?? 100) > 10) return null;

  const pct = lowest.percentRemaining ?? 0;
  const window = QUOTA_WINDOW_LABEL[lowest.window] ?? lowest.window;
  return (
    <div className="busy-banner quota-banner" role="status" aria-live="polite">
      <Gauge size={15} className="busy-icon" />
      <span className="busy-text">
        {pct === 0
          ? `Đã hết hạn mức ${lowest.group} (${window.toLowerCase()}) — ${quotaResetText(lowest.resetsAt)}. Chọn model nhóm khác để tiếp tục.`
          : `Hạn mức ${lowest.group} còn ${pct}% (${window.toLowerCase()}) — ${quotaResetText(lowest.resetsAt)}.`}
      </span>
    </div>
  );
}
