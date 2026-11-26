import { useEffect, useRef } from 'react';
import type { RefObject } from 'react';

export function useSmartAutoScroll(
  containerRef: RefObject<HTMLDivElement | null>,
  forceSeq: number,
  smartSeq: number
): void {
  const prevForceSeq = useRef(forceSeq);
  const prevSmartSeq = useRef(smartSeq);

  useEffect(() => {
    const el = containerRef.current;
    if (!el) return;

    const isForced = forceSeq !== prevForceSeq.current;
    const isSmart = smartSeq !== prevSmartSeq.current;
    prevForceSeq.current = forceSeq;
    prevSmartSeq.current = smartSeq;

    if (isForced) {
      el.scrollTop = el.scrollHeight;
      return;
    }

    if (isSmart) {
      const distanceFromBottom = el.scrollHeight - el.scrollTop - el.clientHeight;
      if (distanceFromBottom < 80) {
        el.scrollTop = el.scrollHeight;
      }
    }
  }, [containerRef, forceSeq, smartSeq]);
}
