import { useRef } from 'react';
import { useSmartAutoScroll } from '../../hooks/useSmartAutoScroll';
import { useChatStore } from '../../store/useChatStore';
import { MessageBubble } from './MessageBubble';
import { WelcomeCard } from './WelcomeCard';

export function ChatStream() {
  const messages = useChatStore((s) => s.messages);
  const isGenerating = useChatStore((s) => s.isGenerating);
  const scrollForceSeq = useChatStore((s) => s.scrollForceSeq);
  const scrollSmartSeq = useChatStore((s) => s.scrollSmartSeq);
  const pinTooltip = useChatStore((s) => s.pinTooltip);
  const setPinTooltip = useChatStore((s) => s.setPinTooltip);

  const listRef = useRef<HTMLDivElement>(null);
  useSmartAutoScroll(listRef, scrollForceSeq, scrollSmartSeq);

  return (
    <main
      ref={listRef}
      className="o-msgs"
      id="chatMessages"
      aria-live="polite"
      aria-busy={isGenerating ? 'true' : undefined}
      onScroll={() => {
        if (pinTooltip) {
          setPinTooltip(null);
        }
      }}
    >
      {messages.length === 0 ? (
        <WelcomeCard />
      ) : (
        messages.map((item) => <MessageBubble key={item.id} item={item} />)
      )}
    </main>
  );
}
