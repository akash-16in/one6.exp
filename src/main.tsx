import { StrictMode } from 'react';
import { createRoot } from 'react-dom/client';
import './index.css';
import App from './App.tsx';
import { SiteStatusGate } from './components/SiteStatusGate.tsx';

createRoot(document.getElementById('root')!).render(
  <StrictMode>
    <SiteStatusGate>
      <App />
    </SiteStatusGate>
  </StrictMode>,
);
