import { StrictMode } from 'react';
import { createRoot } from 'react-dom/client';
import { WebApp } from './App.js';
import './styles/webapp.css';

const rootEl = document.getElementById('root');
if (!rootEl) {
  throw new Error('Missing #root element in web-app index.html.');
}

createRoot(rootEl).render(
  <StrictMode>
    <WebApp />
  </StrictMode>,
);
