import type { ClientCommandType, ClientCommandsMap } from '../types/clientCommands';
import type { HostMessage } from '../types/hostMessages';

interface WebView2Bridge {
  postMessage: (message: unknown) => void;
  addEventListener: (type: 'message', listener: (event: MessageEvent<HostMessage>) => void) => void;
  removeEventListener: (type: 'message', listener: (event: MessageEvent<HostMessage>) => void) => void;
}

declare global {
  interface Window {
    chrome?: {
      webview?: WebView2Bridge;
    };
  }
}

export function hasWebViewBridge(): boolean {
  return Boolean(typeof window !== 'undefined' && window.chrome && window.chrome.webview);
}

export function postToHost<T extends ClientCommandType>(
  type: T,
  ...args: ClientCommandsMap[T] extends void ? [] : [payload: ClientCommandsMap[T]]
): void {
  const payload = (args[0] as Record<string, unknown> | undefined) ?? {};
  if (typeof window !== 'undefined' && window.chrome?.webview) {
    window.chrome.webview.postMessage({ type, ...payload });
  }
}

export function subscribeHostMessages(handler: (msg: HostMessage) => void): () => void {
  const webview = typeof window !== 'undefined' ? window.chrome?.webview : undefined;
  if (!webview) {
    return () => {};
  }

  const listener = (event: MessageEvent<HostMessage>) => {
    const msg = event.data;
    if (!msg || !msg.type) return;
    handler(msg);
  };

  webview.addEventListener('message', listener);
  return () => webview.removeEventListener('message', listener);
}
