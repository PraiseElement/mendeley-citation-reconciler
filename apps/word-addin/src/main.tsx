import { StrictMode } from 'react';
import { createRoot } from 'react-dom/client';
import { WordAddinApp } from './App.js';
import './styles/taskpane.css';

const rootEl = document.getElementById('root');
if (!rootEl) {
  throw new Error('Missing #root element in Word add-in index.html.');
}

createRoot(rootEl).render(
  <StrictMode>
    <WordAddinApp />
  </StrictMode>,
);
