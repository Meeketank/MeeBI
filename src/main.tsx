import React from 'react';
import ReactDOM from 'react-dom/client';
import App from './App';
import 'react-grid-layout/css/styles.css';
import 'react-resizable/css/styles.css';
import './index.css';
import { useStore } from './store/store';
import { useUi } from './store/ui';

// test hook: lets automated browser checks inspect state (development builds only)
if (import.meta.env.DEV) Object.assign(window, { __meebi: { store: useStore, ui: useUi } });

ReactDOM.createRoot(document.getElementById('root')!).render(
  <React.StrictMode>
    <App />
  </React.StrictMode>
);
