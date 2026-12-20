export interface OAuthCallbackPayload {
  type: 'mcr-mendeley-oauth-callback';
  code: string | null;
  state: string | null;
  error: string | null;
  errorDescription: string | null;
}

function buildPayload(search: string, hash: string): OAuthCallbackPayload {
  const query = new URLSearchParams(search.startsWith('?') ? search.slice(1) : search);
  const frag = new URLSearchParams(hash.startsWith('#') ? hash.slice(1) : hash);
  return {
    type: 'mcr-mendeley-oauth-callback',
    code: query.get('code') ?? frag.get('code'),
    state: query.get('state') ?? frag.get('state'),
    error: query.get('error') ?? frag.get('error'),
    errorDescription: query.get('error_description') ?? frag.get('error_description'),
  };
}

function setStatus(message: string): void {
  const el = document.getElementById('oauth-status');
  if (el) {
    el.textContent = message;
  }
}

function deliverPayload(payload: OAuthCallbackPayload): void {
  const serialized = JSON.stringify(payload);
  let delivered = false;

  try {
    if (typeof Office !== 'undefined' && Office.context?.ui?.messageParent) {
      Office.context.ui.messageParent(serialized);
      delivered = true;
    }
  } catch {
    // Fall back to window.opener messaging when running outside an Office dialog.
  }

  if (!delivered && window.opener && typeof window.opener.postMessage === 'function') {
    window.opener.postMessage(payload, window.location.origin);
    delivered = true;
    setTimeout(() => {
      try {
        window.close();
      } catch {
        // Ignore close restrictions.
      }
    }, 150);
  }

  if (payload.error) {
    setStatus(`Sign-in error: ${payload.errorDescription ?? payload.error}`);
  } else if (delivered && payload.code) {
    setStatus('Authorization code received. You may close this window.');
  } else if (payload.code) {
    setStatus(`Copy this authorization code into the MCR task pane: ${payload.code}`);
  } else {
    setStatus('No authorization code was found in the callback URL.');
  }
}

const payload = buildPayload(window.location.search, window.location.hash);

if (typeof Office !== 'undefined' && typeof Office.onReady === 'function') {
  Office.onReady(() => deliverPayload(payload)).catch(() => deliverPayload(payload));
} else {
  deliverPayload(payload);
}
