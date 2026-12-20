export interface WebOAuthCallbackPayload {
  type: 'mcr-web-oauth-callback';
  code: string | null;
  state: string | null;
  error: string | null;
  errorDescription: string | null;
}

export const WEB_OAUTH_CHANNEL_NAME = 'mcr-web-oauth';

function parseCallbackParams(search: string, hash: string): WebOAuthCallbackPayload {
  const query = new URLSearchParams(search.startsWith('?') ? search.slice(1) : search);
  const frag = new URLSearchParams(hash.startsWith('#') ? hash.slice(1) : hash);
  return {
    type: 'mcr-web-oauth-callback',
    code: query.get('code') ?? frag.get('code'),
    state: query.get('state') ?? frag.get('state'),
    error: query.get('error') ?? frag.get('error'),
    errorDescription: query.get('error_description') ?? frag.get('error_description'),
  };
}

function setText(id: string, text: string): void {
  const el = document.getElementById(id);
  if (el) {
    el.textContent = text;
  }
}

const payload = parseCallbackParams(window.location.search, window.location.hash);
let delivered = false;

if (window.opener && typeof window.opener.postMessage === 'function') {
  try {
    window.opener.postMessage(payload, window.location.origin);
    delivered = true;
  } catch {
    // Opener may be inaccessible due to cross-origin isolation.
  }
}

if (typeof BroadcastChannel !== 'undefined') {
  try {
    const channel = new BroadcastChannel(WEB_OAUTH_CHANNEL_NAME);
    channel.postMessage(payload);
    channel.close();
    delivered = true;
  } catch {
    // Ignore BroadcastChannel unavailability.
  }
}

if (payload.error) {
  setText('web-oauth-status', `Sign-in failed: ${payload.errorDescription ?? payload.error}`);
} else if (delivered && payload.code) {
  setText('web-oauth-status', 'Authorization code sent to MCR Web App. You may close this window.');
  setTimeout(() => {
    try {
      window.close();
    } catch {
      // Ignore close restrictions.
    }
  }, 150);
} else if (payload.code) {
  setText('web-oauth-status', 'Copy this authorization code into the MCR Web App:');
  setText('web-oauth-code', payload.code);
} else {
  setText('web-oauth-status', 'No authorization code was found in the callback URL.');
}
