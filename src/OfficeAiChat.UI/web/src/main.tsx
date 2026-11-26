import 'katex/dist/katex.min.css';
import './styles/theme.css';
import './styles/layout.css';
import './styles/chat.css';
import './styles/composer.css';
import './styles/modals.css';

import { StrictMode } from 'react';
import { createRoot } from 'react-dom/client';
import { App } from './App';
import { postToHost } from './bridge/hostBridge';
import { initHostDispatcher } from './bridge/hostDispatcher';
import { applyThemeToDocument, readCachedTheme } from './store/useUiStore';

// Paint in the last theme right away; the host's saved setting (init message) confirms it.
applyThemeToDocument(readCachedTheme());

// Register WebView2 host listener BEFORE signaling ready so the initial 'init' payload is never missed.
initHostDispatcher();

const rootEl = document.getElementById('root');
if (rootEl) {
  createRoot(rootEl).render(
    <StrictMode>
      <App />
    </StrictMode>
  );
}

postToHost('ready');
