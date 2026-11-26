import type { ReactNode } from 'react';

interface ModalBackdropProps {
  id: string;
  isOpen: boolean;
  onClose: () => void;
  ariaLabelledBy?: string;
  wide?: boolean;
  children: ReactNode;
}

export function ModalBackdrop({
  id,
  isOpen,
  onClose,
  ariaLabelledBy,
  wide = false,
  children
}: ModalBackdropProps) {
  return (
    <div
      id={id}
      className={'modal-backdrop' + (isOpen ? ' show' : '')}
      role="dialog"
      aria-modal="true"
      aria-labelledby={ariaLabelledBy}
      onClick={(e) => {
        if (e.target === e.currentTarget) {
          onClose();
        }
      }}
    >
      <div className={'modal-card' + (wide ? ' tools-modal-card' : '')}>
        {isOpen ? children : null}
      </div>
    </div>
  );
}
