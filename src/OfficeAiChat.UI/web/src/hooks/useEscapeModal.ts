import { useEffect } from 'react';
import { useChatStore } from '../store/useChatStore';
import { useUiStore } from '../store/useUiStore';

export function useEscapeModal(): void {
  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key !== 'Escape') return;
      if (useChatStore.getState().pinTooltip) {
        useChatStore.getState().setPinTooltip(null);
      }
      if (useUiStore.getState().activeModal !== null) {
        useUiStore.getState().closeModal();
      }
    };

    document.addEventListener('keydown', onKeyDown);
    return () => document.removeEventListener('keydown', onKeyDown);
  }, []);
}
