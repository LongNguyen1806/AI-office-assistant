import { useUiStore } from '../../store/useUiStore';
import { QuotaBars } from '../quota/QuotaBars';

/** Settings → Tài khoản: the same quota bars as the model picker, with reset times. */
export function QuotaSection() {
  const selectedModel = useUiStore((s) => s.selectedModel);
  return (
    <div className="account-quota">
      <QuotaBars selectedModelText={selectedModel} />
    </div>
  );
}
