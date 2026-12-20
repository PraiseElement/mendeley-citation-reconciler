import { useEffect, useId, useMemo, useRef, useState } from 'react';
import {
  buildMendeleyAuthUrl,
  exchangeAuthorizationCode,
  generatePkcePair,
  getReferenceYear,
  importReferencesFromText,
  InMemoryMendeleyTokenStore,
  MendeleyApiClient,
  refreshAccessToken,
  type CanonicalReference,
  type MendeleyFolder,
  type MendeleyGroup,
  type MendeleyOAuthConfig,
  type PkceChallenge,
} from '@mcr/core';
import type { OAuthCallbackPayload } from '../oauth-callback.js';

const OAUTH_CONFIG_STORAGE_KEY = 'mcr.mendeley.oauthConfig.v2';

interface StoredOAuthConfig {
  clientId: string;
  redirectUri: string;
  tokenProxyUrl: string;
}

function getDefaultTokenProxyUrl(): string {
  return typeof window !== 'undefined' ? '/api/mendeley-oauth-token' : '';
}

function loadStoredOAuthConfig(): StoredOAuthConfig {
  const defaultRedirect =
    typeof window !== 'undefined'
      ? new URL('oauth-callback.html', window.location.href).toString()
      : 'https://localhost:3001/oauth-callback.html';
  const defaultProxy = getDefaultTokenProxyUrl();
  try {
    const raw = window.sessionStorage.getItem(OAUTH_CONFIG_STORAGE_KEY);
    if (!raw) {
      return { clientId: '', redirectUri: defaultRedirect, tokenProxyUrl: defaultProxy };
    }
    const parsed = JSON.parse(raw) as Partial<StoredOAuthConfig>;
    return {
      clientId: parsed.clientId ?? '',
      redirectUri: parsed.redirectUri ?? defaultRedirect,
      tokenProxyUrl: parsed.tokenProxyUrl ?? defaultProxy,
    };
  } catch {
    return { clientId: '', redirectUri: defaultRedirect, tokenProxyUrl: defaultProxy };
  }
}

function saveStoredOAuthConfig(cfg: StoredOAuthConfig): void {
  try {
    window.sessionStorage.setItem(OAUTH_CONFIG_STORAGE_KEY, JSON.stringify(cfg));
  } catch {
    // Ignore storage quota / privacy restrictions.
  }
}

export interface LibraryPanelProps {
  references: CanonicalReference[];
  librarySourceLabel: string;
  onReplaceReferences: (refs: CanonicalReference[], sourceLabel: string) => void;
  onAppendReferences: (refs: CanonicalReference[], sourceLabel: string) => void;
  onNotify: (message: string, kind: 'info' | 'success' | 'warn' | 'error') => void;
}

function formatReferenceAuthors(ref: CanonicalReference): string {
  const authors = ref.csl.author ?? [];
  if (authors.length === 0) return 'Unknown author';
  const first = authors[0]!;
  const firstName = first.family ?? first.literal ?? 'Unknown';
  if (authors.length === 1) return firstName;
  if (authors.length === 2) {
    const second = authors[1]!.family ?? authors[1]!.literal ?? '';
    return `${firstName} & ${second}`;
  }
  return `${firstName} et al.`;
}

export function LibraryPanel({
  references,
  librarySourceLabel,
  onReplaceReferences,
  onAppendReferences,
  onNotify,
}: LibraryPanelProps) {
  const uid = useId();
  const tokenStoreRef = useRef<InMemoryMendeleyTokenStore>(new InMemoryMendeleyTokenStore());
  const pkceRef = useRef<PkceChallenge | null>(null);

  const [oauthConfig, setOauthConfig] = useState<StoredOAuthConfig>(loadStoredOAuthConfig);
  const [clientSecret, setClientSecret] = useState('');
  const [hasServerSecret, setHasServerSecret] = useState(false);
  const [isConnected, setIsConnected] = useState(false);
  const [pendingAuthCode, setPendingAuthCode] = useState('');
  const [manualBearerToken, setManualBearerToken] = useState('');
  const [groups, setGroups] = useState<MendeleyGroup[]>([]);
  const [folders, setFolders] = useState<MendeleyFolder[]>([]);
  const [selectedGroupId, setSelectedGroupId] = useState('');
  const [selectedFolderId, setSelectedFolderId] = useState('');
  const [isBusy, setIsBusy] = useState(false);

  const [offlineText, setOfflineText] = useState('');
  const [offlineFormat, setOfflineFormat] = useState<'auto' | 'ris' | 'bibtex'>('auto');
  const [searchQuery, setSearchQuery] = useState('');

  useEffect(() => {
    saveStoredOAuthConfig(oauthConfig);
  }, [oauthConfig]);

  useEffect(() => {
    if (typeof fetch !== 'function' || typeof window === 'undefined') return;
    const protocol = window.location.protocol;
    if (protocol !== 'http:' && protocol !== 'https:') return;
    let cancelled = false;
    void fetch('/api/mendeley-oauth-token', { method: 'GET' })
      .then(async (res) => {
        if (!res.ok) return;
        const data = (await res.json()) as {
          defaultClientId?: string | null;
          hasServerSecret?: boolean;
        };
        if (cancelled) return;
        if (data.hasServerSecret) {
          setHasServerSecret(true);
        }
        if (data.defaultClientId) {
          setOauthConfig((prev) =>
            prev.clientId.trim() ? prev : { ...prev, clientId: data.defaultClientId ?? '' },
          );
        }
      })
      .catch(() => {
        // Ignore when running offline or inside jsdom tests.
      });
    return () => {
      cancelled = true;
    };
  }, []);

  const uuidCount = useMemo(
    () => references.filter((r) => Boolean(r.mendeley_uuid)).length,
    [references],
  );

  const filteredReferences = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    if (!q) return references;
    return references.filter((ref) => {
      const hay = [
        ref.csl.title ?? '',
        formatReferenceAuthors(ref),
        String(getReferenceYear(ref.csl) ?? ''),
        ref.doi ?? '',
        ref.mendeley_uuid ?? '',
        ref.csl['container-title'] ?? '',
      ]
        .join(' ')
        .toLowerCase();
      return hay.includes(q);
    });
  }, [references, searchQuery]);

  const buildClientOAuthConfig = (): MendeleyOAuthConfig => ({
    clientId: oauthConfig.clientId.trim(),
    redirectUri: oauthConfig.redirectUri.trim(),
    tokenProxyUrl: oauthConfig.tokenProxyUrl.trim() || undefined,
    clientSecret: clientSecret.trim() || undefined,
  });

  const getValidAccessToken = async (): Promise<string> => {
    const store = tokenStoreRef.current;
    const tokens = store.getTokens();
    if (!tokens) {
      throw new Error('Not signed in to Mendeley. Sign in or provide a session token first.');
    }
    if (tokens.refreshToken && Date.now() > tokens.expiresAt - 60_000) {
      const refreshed = await refreshAccessToken(buildClientOAuthConfig(), tokens.refreshToken);
      store.setTokens(refreshed);
      return refreshed.accessToken;
    }
    return tokens.accessToken;
  };

  const loadGroupsAndFolders = async (accessTokenOverride?: string) => {
    const client = new MendeleyApiClient({
      accessToken: accessTokenOverride ?? (() => getValidAccessToken()),
    });
    const [nextGroups, nextFolders] = await Promise.all([
      client.listGroups(),
      client.listFolders(),
    ]);
    setGroups(nextGroups);
    setFolders(nextFolders);
    setIsConnected(true);
    onNotify(
      `Connected to Mendeley (${nextFolders.length} collections, ${nextGroups.length} groups).`,
      'success',
    );
  };

  const exchangeCode = async (code: string, returnedState?: string) => {
    if (!pkceRef.current) {
      onNotify('Start Mendeley Sign-In first so the PKCE verifier is available.', 'warn');
      return;
    }
    setIsBusy(true);
    try {
      const tokens = await exchangeAuthorizationCode(buildClientOAuthConfig(), {
        code: code.trim(),
        codeVerifier: pkceRef.current.codeVerifier,
        expectedState: pkceRef.current.state,
        returnedState,
      });
      tokenStoreRef.current.setTokens(tokens);
      setPendingAuthCode('');
      await loadGroupsAndFolders(tokens.accessToken);
    } catch (err) {
      onNotify(
        err instanceof Error ? err.message : 'Mendeley OAuth code exchange failed.',
        'error',
      );
    } finally {
      setIsBusy(false);
    }
  };

  const handleStartOAuth = async () => {
    if (!oauthConfig.clientId.trim()) {
      onNotify('Enter your Mendeley OAuth Client ID before signing in.', 'warn');
      return;
    }
    setIsBusy(true);
    try {
      const pkce = await generatePkcePair();
      pkceRef.current = pkce;
      const authUrl = buildMendeleyAuthUrl(buildClientOAuthConfig(), pkce);

      if (typeof Office !== 'undefined' && Office.context?.ui?.displayDialogAsync) {
        Office.context.ui.displayDialogAsync(
          authUrl,
          { height: 65, width: 45, promptBeforeOpen: false },
          (result) => {
            if (result.status !== Office.AsyncResultStatus.Succeeded) {
              onNotify(
                result.error?.message ?? 'Could not open Mendeley sign-in dialog.',
                'error',
              );
              return;
            }
            const dialog = result.value;
            dialog.addEventHandler(Office.EventType.DialogMessageReceived, (arg) => {
              dialog.close();
              if (!('message' in arg) || typeof arg.message !== 'string') return;
              try {
                const payload = JSON.parse(arg.message) as OAuthCallbackPayload;
                if (payload.error) {
                  onNotify(`Sign-in failed: ${payload.errorDescription ?? payload.error}`, 'error');
                } else if (payload.code) {
                  void exchangeCode(payload.code, payload.state ?? undefined);
                }
              } catch {
                onNotify('Received malformed OAuth callback payload.', 'error');
              }
            });
          },
        );
      } else {
        const popup = window.open(authUrl, 'mcr-mendeley-oauth', 'width=520,height=680');
        const onMessage = (event: MessageEvent<unknown>) => {
          if (event.origin !== window.location.origin) return;
          const data = event.data as Partial<OAuthCallbackPayload> | null;
          if (!data || data.type !== 'mcr-mendeley-oauth-callback') return;
          window.removeEventListener('message', onMessage);
          if (data.error) {
            onNotify(`Sign-in failed: ${data.errorDescription ?? data.error}`, 'error');
          } else if (data.code) {
            void exchangeCode(data.code, data.state ?? undefined);
          }
        };
        window.addEventListener('message', onMessage);
        if (!popup) {
          onNotify(
            'Popup was blocked. Allow popups or paste the authorization code manually.',
            'warn',
          );
        } else {
          onNotify('Complete Mendeley sign-in in the opened window.', 'info');
        }
      }
    } catch (err) {
      onNotify(err instanceof Error ? err.message : 'Unable to start OAuth flow.', 'error');
    } finally {
      setIsBusy(false);
    }
  };

  const handleUseManualToken = async () => {
    const token = manualBearerToken.trim();
    if (!token) {
      onNotify('Paste a Mendeley access token first.', 'warn');
      return;
    }
    setIsBusy(true);
    try {
      tokenStoreRef.current.setTokens({
        accessToken: token,
        tokenType: 'bearer',
        expiresIn: 3600,
        expiresAt: Date.now() + 3600_000,
      });
      setManualBearerToken('');
      await loadGroupsAndFolders(token);
    } catch (err) {
      tokenStoreRef.current.clear();
      setIsConnected(false);
      onNotify(err instanceof Error ? err.message : 'Failed to verify access token.', 'error');
    } finally {
      setIsBusy(false);
    }
  };

  const handleDisconnect = () => {
    tokenStoreRef.current.clear();
    pkceRef.current = null;
    setIsConnected(false);
    setGroups([]);
    setFolders([]);
    setSelectedGroupId('');
    setSelectedFolderId('');
    onNotify('Cleared in-memory Mendeley session token.', 'info');
  };

  const handleLoadMendeleyDocs = async () => {
    setIsBusy(true);
    try {
      const client = new MendeleyApiClient({
        accessToken: () => getValidAccessToken(),
      });
      const docs = await client.listDocuments({
        folderId: selectedFolderId || undefined,
        groupId: selectedGroupId || undefined,
      });
      const folderName = folders.find((f) => f.id === selectedFolderId)?.name;
      const groupName = groups.find((g) => g.id === selectedGroupId)?.name;
      const scopeParts = [groupName, folderName].filter(Boolean);
      const label =
        scopeParts.length > 0 ? `Mendeley API (${scopeParts.join(' / ')})` : 'Mendeley API (All)';
      onReplaceReferences(docs, label);
      onNotify(`Loaded ${docs.length} references from ${label}.`, 'success');
    } catch (err) {
      onNotify(
        err instanceof Error ? err.message : 'Failed to load documents from Mendeley API.',
        'error',
      );
    } finally {
      setIsBusy(false);
    }
  };

  const handleImportOfflineText = (mode: 'replace' | 'append') => {
    if (!offlineText.trim()) {
      onNotify('Paste RIS or BibTeX content or upload a file first.', 'warn');
      return;
    }
    try {
      const parsed = importReferencesFromText(offlineText, offlineFormat);
      if (parsed.length === 0) {
        onNotify('No valid references were parsed from the provided text.', 'warn');
        return;
      }
      const label = `Offline ${offlineFormat.toUpperCase()} import`;
      if (mode === 'replace') {
        onReplaceReferences(parsed, label);
      } else {
        onAppendReferences(parsed, label);
      }
      onNotify(`Imported ${parsed.length} offline references.`, 'success');
    } catch (err) {
      onNotify(err instanceof Error ? err.message : 'Failed to parse RIS/BibTeX text.', 'error');
    }
  };

  const handleUploadFile = async (event: React.ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0];
    if (!file) return;
    try {
      const text = await file.text();
      setOfflineText(text);
      const parsed = importReferencesFromText(text, offlineFormat);
      if (parsed.length === 0) {
        onNotify(`Loaded ${file.name}, but no references were detected.`, 'warn');
        return;
      }
      onReplaceReferences(parsed, `Offline file (${file.name})`);
      onNotify(`Imported ${parsed.length} references from ${file.name}.`, 'success');
    } catch (err) {
      onNotify(err instanceof Error ? err.message : 'Could not read reference file.', 'error');
    } finally {
      event.target.value = '';
    }
  };

  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: '0.8rem' }}>
      <section className="mcr-card" aria-labelledby={`${uid}-mendeley-heading`}>
        <div className="mcr-header-row">
          <h2 id={`${uid}-mendeley-heading`} className="mcr-section-title">
            Mendeley API (OAuth 2.0 + PKCE)
          </h2>
          <div className="mcr-chip-row">
            {hasServerSecret && (
              <span className="mcr-badge mcr-badge-success">✓ Server Secret</span>
            )}
            <span className={`mcr-badge ${isConnected ? 'mcr-badge-success' : 'mcr-badge-info'}`}>
              {isConnected ? '● Connected' : '○ Disconnected'}
            </span>
          </div>
        </div>
        <p className="mcr-muted">
          Connect Mendeley Reference Manager for live Document UUIDs (native Mode 1 output). Tokens
          remain strictly in memory.
        </p>

        <div className="mcr-grid-two">
          <div className="mcr-field">
            <label htmlFor={`${uid}-client-id`}>Client ID</label>
            <input
              id={`${uid}-client-id`}
              className="mcr-input"
              type="text"
              autoComplete="off"
              value={oauthConfig.clientId}
              onChange={(e) => setOauthConfig((prev) => ({ ...prev, clientId: e.target.value }))}
              placeholder="e.g. 12345"
            />
          </div>
          <div className="mcr-field">
            <label htmlFor={`${uid}-redirect-uri`}>Redirect URI</label>
            <input
              id={`${uid}-redirect-uri`}
              className="mcr-input"
              type="url"
              value={oauthConfig.redirectUri}
              onChange={(e) => setOauthConfig((prev) => ({ ...prev, redirectUri: e.target.value }))}
            />
          </div>
        </div>

        <div className="mcr-field">
          <label htmlFor={`${uid}-client-secret`}>
            {hasServerSecret
              ? 'Client Secret (optional — configured on server)'
              : 'Client Secret (from Mendeley "Generate secret")'}
          </label>
          <input
            id={`${uid}-client-secret`}
            className="mcr-input"
            type="password"
            autoComplete="off"
            value={clientSecret}
            onChange={(e) => setClientSecret(e.target.value)}
            placeholder={hasServerSecret ? 'Using Vercel server secret' : 'In-memory only'}
          />
        </div>

        <div className="mcr-field">
          <label htmlFor={`${uid}-proxy-url`}>Token Proxy Endpoint (CORS)</label>
          <input
            id={`${uid}-proxy-url`}
            className="mcr-input"
            type="text"
            value={oauthConfig.tokenProxyUrl}
            onChange={(e) =>
              setOauthConfig((prev) => ({ ...prev, tokenProxyUrl: e.target.value }))
            }
          />
        </div>

        <div className="mcr-btn-row">
          <button
            type="button"
            className="mcr-btn mcr-btn-primary"
            disabled={isBusy}
            onClick={() => void handleStartOAuth()}
          >
            Sign in with Mendeley
          </button>
          {isConnected && (
            <button
              type="button"
              className="mcr-btn mcr-btn-danger"
              onClick={handleDisconnect}
            >
              Disconnect
            </button>
          )}
        </div>

        <details>
          <summary className="mcr-muted" style={{ cursor: 'pointer', fontWeight: 600 }}>
            Manual auth code or session bearer token
          </summary>
          <div style={{ display: 'flex', flexDirection: 'column', gap: '0.5rem', marginTop: '0.5rem' }}>
            <div className="mcr-field">
              <label htmlFor={`${uid}-auth-code`}>Authorization code (after sign-in)</label>
              <input
                id={`${uid}-auth-code`}
                className="mcr-input"
                type="text"
                autoComplete="off"
                value={pendingAuthCode}
                onChange={(e) => setPendingAuthCode(e.target.value)}
              />
            </div>
            <button
              type="button"
              className="mcr-btn mcr-btn-sm"
              disabled={isBusy || !pendingAuthCode.trim()}
              onClick={() => void exchangeCode(pendingAuthCode)}
            >
              Exchange Code
            </button>
            <div className="mcr-field">
              <label htmlFor={`${uid}-bearer`}>Or paste short-lived Bearer access token</label>
              <input
                id={`${uid}-bearer`}
                className="mcr-input"
                type="password"
                autoComplete="off"
                value={manualBearerToken}
                onChange={(e) => setManualBearerToken(e.target.value)}
              />
            </div>
            <button
              type="button"
              className="mcr-btn mcr-btn-sm"
              disabled={isBusy || !manualBearerToken.trim()}
              onClick={() => void handleUseManualToken()}
            >
              Connect with Token
            </button>
          </div>
        </details>

        {isConnected && (
          <div style={{ display: 'flex', flexDirection: 'column', gap: '0.5rem' }}>
            <div className="mcr-grid-two">
              <div className="mcr-field">
                <label htmlFor={`${uid}-group`}>Group (optional)</label>
                <select
                  id={`${uid}-group`}
                  className="mcr-select"
                  value={selectedGroupId}
                  onChange={(e) => setSelectedGroupId(e.target.value)}
                >
                  <option value="">Personal Library</option>
                  {groups.map((g) => (
                    <option key={g.id} value={g.id}>
                      {g.name}
                    </option>
                  ))}
                </select>
              </div>
              <div className="mcr-field">
                <label htmlFor={`${uid}-folder`}>Collection / Folder (optional)</label>
                <select
                  id={`${uid}-folder`}
                  className="mcr-select"
                  value={selectedFolderId}
                  onChange={(e) => setSelectedFolderId(e.target.value)}
                >
                  <option value="">All Documents</option>
                  {folders.map((f) => (
                    <option key={f.id} value={f.id}>
                      {f.name}
                    </option>
                  ))}
                </select>
              </div>
            </div>
            <button
              type="button"
              className="mcr-btn mcr-btn-primary"
              disabled={isBusy}
              onClick={() => void handleLoadMendeleyDocs()}
            >
              Load Selected Collection
            </button>
          </div>
        )}
      </section>

      <section className="mcr-card" aria-labelledby={`${uid}-offline-heading`}>
        <h2 id={`${uid}-offline-heading`} className="mcr-section-title">
          Offline RIS / BibTeX Fallback
        </h2>
        <p className="mcr-muted">
          Offline records without verified Mendeley UUIDs automatically use Mode 2 (MCR-managed
          Standalone CSL) output.
        </p>
        <div className="mcr-grid-two">
          <div className="mcr-field">
            <label htmlFor={`${uid}-file`}>Upload .ris or .bib file</label>
            <input
              id={`${uid}-file`}
              className="mcr-input"
              type="file"
              accept=".ris,.bib,.txt"
              onChange={(e) => void handleUploadFile(e)}
            />
          </div>
          <div className="mcr-field">
            <label htmlFor={`${uid}-fmt`}>Format</label>
            <select
              id={`${uid}-fmt`}
              className="mcr-select"
              value={offlineFormat}
              onChange={(e) => setOfflineFormat(e.target.value as 'auto' | 'ris' | 'bibtex')}
            >
              <option value="auto">Auto-detect</option>
              <option value="ris">RIS</option>
              <option value="bibtex">BibTeX</option>
            </select>
          </div>
        </div>
        <div className="mcr-field">
          <label htmlFor={`${uid}-paste`}>Or paste RIS / BibTeX entries</label>
          <textarea
            id={`${uid}-paste`}
            className="mcr-textarea"
            value={offlineText}
            onChange={(e) => setOfflineText(e.target.value)}
            placeholder={'TY  - JOUR\nAU  - Smith, Jane\nTI  - Example study\nPY  - 2022\nER  -'}
          />
        </div>
        <div className="mcr-btn-row">
          <button
            type="button"
            className="mcr-btn mcr-btn-primary"
            onClick={() => handleImportOfflineText('replace')}
          >
            Import Library (Replace)
          </button>
          <button
            type="button"
            className="mcr-btn"
            onClick={() => handleImportOfflineText('append')}
          >
            Append Entries
          </button>
        </div>
      </section>

      <section className="mcr-card" aria-labelledby={`${uid}-loaded-heading`}>
        <div className="mcr-header-row">
          <h2 id={`${uid}-loaded-heading`} className="mcr-section-title">
            Loaded References ({references.length})
          </h2>
          <span
            className={`mcr-badge ${
              references.length > 0 && uuidCount === references.length
                ? 'mcr-badge-success'
                : uuidCount > 0
                  ? 'mcr-badge-warn'
                  : 'mcr-badge-info'
            }`}
          >
            {uuidCount === references.length && references.length > 0
              ? '✓ UUID Parity (Native Mode 1 Ready)'
              : `${uuidCount}/${references.length} Mendeley UUIDs`}
          </span>
        </div>
        <p className="mcr-muted">Source: {librarySourceLabel}</p>

        <div role="search" aria-label="Filter loaded references">
          <div className="mcr-field">
            <label htmlFor={`${uid}-ref-search`}>Search library</label>
            <input
              id={`${uid}-ref-search`}
              className="mcr-input"
              type="search"
              value={searchQuery}
              onChange={(e) => setSearchQuery(e.target.value)}
              placeholder="Title, author, year, DOI, or UUID…"
            />
          </div>
        </div>

        {filteredReferences.length === 0 ? (
          <p className="mcr-muted">No matching references loaded yet.</p>
        ) : (
          <ul className="mcr-list">
            {filteredReferences.slice(0, 50).map((ref) => (
              <li key={ref.source_record_key} className="mcr-ref-row">
                <div style={{ fontWeight: 650 }}>
                  {ref.csl.title ?? '(Untitled reference)'}
                </div>
                <div className="mcr-muted">
                  {formatReferenceAuthors(ref)} ({getReferenceYear(ref.csl) ?? 'n.d.'})
                  {ref.csl['container-title'] ? ` · ${ref.csl['container-title']}` : ''}
                </div>
                <div className="mcr-chip-row" style={{ marginTop: '0.25rem' }}>
                  <span
                    className={`mcr-badge ${
                      ref.mendeley_uuid ? 'mcr-badge-success' : 'mcr-badge-warn'
                    }`}
                  >
                    {ref.mendeley_uuid ? '✓ UUID' : `⚠ Offline (${ref.source_kind})`}
                  </span>
                  {ref.doi && <span className="mcr-badge mcr-badge-info">DOI: {ref.doi}</span>}
                </div>
              </li>
            ))}
          </ul>
        )}
      </section>
    </div>
  );
}
