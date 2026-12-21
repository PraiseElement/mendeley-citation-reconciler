import { encodeUtf8Base64 } from '../schema/index.js';
import type { MendeleyOAuthConfig, MendeleyTokenSet, PkceChallenge } from './types.js';

export const DEFAULT_MENDELEY_AUTHORIZE_URL = 'https://api.mendeley.com/oauth/authorize';
export const DEFAULT_MENDELEY_TOKEN_URL = 'https://api.mendeley.com/oauth/token';
export const DEFAULT_MENDELEY_SCOPE = 'all';

export class MendeleyOAuthError extends Error {
  readonly status?: number;
  readonly oauthError?: string;

  constructor(message: string, options?: { status?: number; oauthError?: string }) {
    super(message);
    this.name = 'MendeleyOAuthError';
    this.status = options?.status;
    this.oauthError = options?.oauthError;
  }
}

/**
 * RFC 4648 URL-safe Base64 encoding without padding (browser/WebView2 safe).
 */
export function base64UrlEncode(bytes: Uint8Array): string {
  let binary = '';
  for (let i = 0; i < bytes.length; i += 1) {
    binary += String.fromCharCode(bytes[i]!);
  }
  return btoa(binary).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
}

/**
 * Compute RFC 7636 S256 PKCE code challenge from a code verifier using Web Crypto API.
 */
export async function computePkceCodeChallenge(codeVerifier: string): Promise<string> {
  const cryptoApi = globalThis.crypto;
  if (!cryptoApi?.subtle) {
    throw new MendeleyOAuthError('Web Crypto API (crypto.subtle) is unavailable for PKCE.');
  }
  const encoded = new Uint8Array(new TextEncoder().encode(codeVerifier));
  const digest = await cryptoApi.subtle.digest('SHA-256', encoded);
  return base64UrlEncode(new Uint8Array(digest));
}

/**
 * Generate a cryptographic PKCE verifier, S256 challenge, and CSRF state token.
 */
export async function generatePkcePair(): Promise<PkceChallenge> {
  const cryptoApi = globalThis.crypto;
  if (!cryptoApi?.getRandomValues) {
    throw new MendeleyOAuthError('Web Crypto API (crypto.getRandomValues) is unavailable.');
  }

  const verifierBytes = new Uint8Array(32);
  cryptoApi.getRandomValues(verifierBytes);
  const codeVerifier = base64UrlEncode(verifierBytes);

  const stateBytes = new Uint8Array(16);
  cryptoApi.getRandomValues(stateBytes);
  const state = base64UrlEncode(stateBytes);

  const codeChallenge = await computePkceCodeChallenge(codeVerifier);
  return {
    codeVerifier,
    codeChallenge,
    codeChallengeMethod: 'S256',
    state,
  };
}

/**
 * Build the Mendeley OAuth 2.0 Authorization Code + PKCE URL.
 */
export function buildMendeleyAuthUrl(
  config: MendeleyOAuthConfig,
  pkce: Pick<PkceChallenge, 'codeChallenge' | 'state'>,
): string {
  const url = new URL(config.authorizeUrl ?? DEFAULT_MENDELEY_AUTHORIZE_URL);
  url.searchParams.set('client_id', config.clientId);
  url.searchParams.set('redirect_uri', config.redirectUri);
  url.searchParams.set('response_type', 'code');
  url.searchParams.set('scope', config.scope ?? DEFAULT_MENDELEY_SCOPE);
  url.searchParams.set('state', pkce.state);
  url.searchParams.set('code_challenge', pkce.codeChallenge);
  url.searchParams.set('code_challenge_method', 'S256');
  return url.toString();
}

interface RawOAuthTokenResponse {
  access_token?: string;
  refresh_token?: string;
  token_type?: string;
  expires_in?: number;
  scope?: string;
  error?: string;
  error_description?: string;
}

async function postTokenRequest(
  config: MendeleyOAuthConfig,
  bodyParams: URLSearchParams,
): Promise<MendeleyTokenSet> {
  const endpoint = config.tokenProxyUrl ?? config.tokenUrl ?? DEFAULT_MENDELEY_TOKEN_URL;
  const customFetch = config.fetchFn;
  if (!customFetch && typeof globalThis.fetch !== 'function') {
    throw new MendeleyOAuthError('Global fetch API is unavailable for OAuth token exchange.');
  }
  const fetchFn = customFetch
    ? (input: RequestInfo | URL, init?: RequestInit) => customFetch.call(globalThis, input, init)
    : (input: RequestInfo | URL, init?: RequestInit) => globalThis.fetch(input, init);

  const headers: Record<string, string> = {
    'Content-Type': 'application/x-www-form-urlencoded',
    Accept: 'application/json',
  };

  const clientSecret = config.clientSecret?.trim();
  if (clientSecret) {
    headers['Authorization'] = `Basic ${encodeUtf8Base64(`${config.clientId}:${clientSecret}`)}`;
    bodyParams.delete('client_id');
  }

  const response = await fetchFn(endpoint, {
    method: 'POST',
    headers,
    body: bodyParams.toString(),
  });

  let parsed: RawOAuthTokenResponse = {};
  try {
    parsed = (await response.json()) as RawOAuthTokenResponse;
  } catch {
    // Non-JSON response handled below
  }

  if (!response.ok || !parsed.access_token) {
    const reason =
      parsed.error_description ?? parsed.error ?? `HTTP ${response.status} ${response.statusText}`;
    throw new MendeleyOAuthError(`Mendeley OAuth token request failed: ${reason}`, {
      status: response.status,
      oauthError: parsed.error,
    });
  }

  const expiresIn = typeof parsed.expires_in === 'number' ? parsed.expires_in : 3600;
  return {
    accessToken: parsed.access_token,
    refreshToken: parsed.refresh_token,
    tokenType: parsed.token_type ?? 'bearer',
    expiresIn,
    expiresAt: Date.now() + expiresIn * 1000,
    scope: parsed.scope,
  };
}

/**
 * Exchange an authorization code + PKCE verifier for short-lived Mendeley OAuth tokens.
 */
export async function exchangeAuthorizationCode(
  config: MendeleyOAuthConfig,
  params: {
    code: string;
    codeVerifier: string;
    expectedState?: string;
    returnedState?: string;
  },
): Promise<MendeleyTokenSet> {
  if (params.expectedState !== undefined && params.expectedState !== params.returnedState) {
    throw new MendeleyOAuthError('OAuth state mismatch; possible CSRF or stale callback.');
  }

  const form = new URLSearchParams();
  form.set('grant_type', 'authorization_code');
  form.set('code', params.code);
  form.set('redirect_uri', config.redirectUri);
  form.set('client_id', config.clientId);
  form.set('code_verifier', params.codeVerifier);

  return postTokenRequest(config, form);
}

/**
 * Refresh an expired Mendeley access token using a refresh token.
 */
export async function refreshAccessToken(
  config: MendeleyOAuthConfig,
  refreshToken: string,
): Promise<MendeleyTokenSet> {
  const form = new URLSearchParams();
  form.set('grant_type', 'refresh_token');
  form.set('refresh_token', refreshToken);
  form.set('client_id', config.clientId);

  return postTokenRequest(config, form);
}
