import React from 'react';
import ReactDOM from 'react-dom/client';
import App from './App';
import 'react-grid-layout/css/styles.css';
import 'react-resizable/css/styles.css';
import '@fontsource-variable/inter';
import '@fontsource/jetbrains-mono/400.css';
import '@fontsource/jetbrains-mono/500.css';
import './index.css';
import { useStore } from './store/store';
import { useUi } from './store/ui';
import { initPlatform } from './desktop';
import { loadDictionary } from './engine/english';

// test hook: lets automated browser checks inspect state (development builds only)
if (import.meta.env.DEV) Object.assign(window, { __meebi: { store: useStore, ui: useUi } });

initPlatform();
// the full English dictionary loads in the background once the first screen is up
setTimeout(() => void loadDictionary(), 1500);

// page speed for the website (Vercel Speed Insights); never in the desktop app or a local preview
if (import.meta.env.PROD && !window.__TAURI_INTERNALS__ && location.protocol === 'https:' && !/(^|\.)localhost$|^127\./.test(location.hostname)) {
  void import('@vercel/speed-insights').then(m => m.injectSpeedInsights({ framework: 'vite' })).catch(() => undefined);
}

ReactDOM.createRoot(document.getElementById('root')!).render(
  <React.StrictMode>
    <App />
  </React.StrictMode>
);
