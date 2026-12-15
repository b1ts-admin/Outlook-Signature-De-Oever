import { broadcastResponseToMainFrame } from '@azure/msal-browser/redirect-bridge';

// MSAL v5 silent SPA callback. Deliberately isolated from Office and application code.
void broadcastResponseToMainFrame().catch(() => {
  const status = document.getElementById('status');
  if (status) status.textContent = 'Aanmelden is niet gelukt. Sluit dit venster en probeer opnieuw.';
});
