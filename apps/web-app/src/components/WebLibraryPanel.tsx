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
import { WEB_OAUTH_CHANNEL_NAME, type WebOAuthCallbackPayload } from '../oauth-callback.js';
import { createSampleWebLibrary, readBrowserFileText } from '../state/manuscriptSession.js';

const OAUTH_CONFIG_KEY = 'mcr.web.mendeley.oauthConfig.v2';

interface StoredWebOAuthConfig {
  clientId: string;
  redirectUri: string;
  tokenProxyUrl: string;
}

function getDefaultTokenProxyUrl(): string {
  return typeof window !== 'undefined' ? '/api/mendeley-oauth-token' : '';
}

function loadStoredConfig(): StoredWebOAuthConfig {
  const defaultRedirect =
    typeof window !== 'undefined'
      ? new URL('oauth-callback.html', window.location.href).toString()
      : 'http://localhost:5173/oauth-callback.html';
  const defaultProxy = getDefaultTokenProxyUrl();
  try {
    const raw = window.sessionStorage.getItem(OAUTH_CONFIG_KEY);
    if (!raw) {
      return { clientId: '', redirectUri: defaultRedirect, tokenProxyUrl: defaultProxy };
    }
    const parsed = JSON.parse(raw) as Partial<StoredWebOAuthConfig>;
    return {
      clientId: parsed.clientId ?? '',
      redirectUri: parsed.redirectUri ?? defaultRedirect,
      tokenProxyUrl: parsed.tokenProxyUrl ?? defaultProxy,
    };
  } catch {
    return { clientId: '', redirectUri: defaultRedirect, tokenProxyUrl: defaultProxy };
  }
}

function saveStoredConfig(cfg: StoredWebOAuthConfig): void {
  try {
    window.sessionStorage.setItem(OAUTH_CONFIG_KEY, JSON.stringify(cfg));
  } catch {
    // Ignore privacy/quota storage failures.
  }
}

function formatAuthors(ref: CanonicalReference): string {
  const authors = ref.csl.author ?? [];
  if (authors.length === 0) return 'Unknown author';
  const first = authors[0]!;
  const firstSurname = first.family ?? first.literal ?? 'Unknown';
  if (authors.length === 1) return firstSurname;
  if (authors.length === 2) {
    return `${firstSurname} & ${authors[1]!.family ?? authors[1]!.literal ?? ''}`;
  }
  return `${firstSurname} et al.`;
}

export interface WebLibraryPanelProps {
  references: CanonicalReference[];
  sourceLabel: string;
  hasManuscript: boolean;
  onReplaceReferences: (refs: CanonicalReference[], label: string) => void;
  onAppendReferences: (refs: CanonicalReference[], label: string) => void;
  onContinueToReview: () => void;
  onNotify: (message: string, kind: 'info' | 'success' | 'warn' | 'error') => void;
}

export function WebLibraryPanel({
  references,
  sourceLabel,
  hasManuscript,
  onReplaceReferences,
  onAppendReferences,
  onContinueToReview,
  onNotify,
}: WebLibraryPanelProps) {
  const uid = useId();
  const tokenStoreRef = useRef(new InMemoryMendeleyTokenStore());
  const pkceRef = useRef<PkceChallenge | null>(null);

  const [oauthConfig, setOauthConfig] = useState<StoredWebOAuthConfig>(loadStoredConfig);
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
    saveStoredConfig(oauthConfig);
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
        // Running without serverless endpoint (e.g. unit test or static file preview).
      });
    return () => {
      cancelled = true;
    };
  }, []);

  const uuidCount = useMemo(
    () => references.filter((r) => Boolean(r.mendeley_uuid)).length,
    [references],
  );

  const filteredRefs = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    if (!q) return references;
    return references.filter((ref) =>
      [
        ref.csl.title ?? '',
        formatAuthors(ref),
        String(getReferenceYear(ref.csl) ?? ''),
        ref.doi ?? '',
        ref.mendeley_uuid ?? '',
        ref.csl['container-title'] ?? '',
      ]
        .join(' ')
        .toLowerCase()
        .includes(q),
    );
  }, [references, searchQuery]);

  const buildOAuthConfig = (): MendeleyOAuthConfig => ({
    clientId: oauthConfig.clientId.trim(),
    redirectUri: oauthConfig.redirectUri.trim(),
    tokenProxyUrl: oauthConfig.tokenProxyUrl.trim() || undefined,
    clientSecret: clientSecret.trim() || undefined,
  });

  const getValidToken = async (): Promise<string> => {
    const store = tokenStoreRef.current;
    const tokens = store.getTokens();
    if (!tokens) {
      throw new Error('Not connected to Mendeley. Sign in or paste a session token first.');
    }
    if (tokens.refreshToken && Date.now() > tokens.expiresAt - 60_000) {
      const refreshed = await refreshAccessToken(buildOAuthConfig(), tokens.refreshToken);
      store.setTokens(refreshed);
      return refreshed.accessToken;
    }
    return tokens.accessToken;
  };

  const loadCollections = async (tokenOverride?: string) => {
    const client = new MendeleyApiClient({
      accessToken: tokenOverride ?? (() => getValidToken()),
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
      onNotify('Start Mendeley Sign-In first to generate a PKCE verifier.', 'warn');
      return;
    }
    setIsBusy(true);
    try {
      const tokens = await exchangeAuthorizationCode(buildOAuthConfig(), {
        code: code.trim(),
        codeVerifier: pkceRef.current.codeVerifier,
        expectedState: pkceRef.current.state,
        returnedState,
      });
      tokenStoreRef.current.setTokens(tokens);
      setPendingAuthCode('');
      await loadCollections(tokens.accessToken);
    } catch (err) {
      onNotify(err instanceof Error ? err.message : 'OAuth token exchange failed.', 'error');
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
      const authUrl = buildMendeleyAuthUrl(buildOAuthConfig(), pkce);

      const handlePayload = (payload: Partial<WebOAuthCallbackPayload> | null) => {
        if (!payload || payload.type !== 'mcr-web-oauth-callback') return false;
        if (payload.error) {
          onNotify(`Sign-in error: ${payload.errorDescription ?? payload.error}`, 'error');
        } else if (payload.code) {
          void exchangeCode(payload.code, payload.state ?? undefined);
        }
        return true;
      };

      const onWindowMessage = (event: MessageEvent<unknown>) => {
        if (event.origin !== window.location.origin) return;
        if (handlePayload(event.data as Partial<WebOAuthCallbackPayload> | null)) {
          window.removeEventListener('message', onWindowMessage);
          channel?.close();
        }
      };
      window.addEventListener('message', onWindowMessage);

      let channel: BroadcastChannel | null = null;
      if (typeof BroadcastChannel !== 'undefined') {
        channel = new BroadcastChannel(WEB_OAUTH_CHANNEL_NAME);
        channel.onmessage = (event: MessageEvent<unknown>) => {
          if (handlePayload(event.data as Partial<WebOAuthCallbackPayload> | null)) {
            window.removeEventListener('message', onWindowMessage);
            channel?.close();
          }
        };
      }

      const popup = window.open(authUrl, 'mcr-web-mendeley-oauth', 'width=540,height=700');
      if (!popup) {
        onNotify(
          'Popup blocked by browser. Allow popups or paste the authorization code manually.',
          'warn',
        );
      } else {
        onNotify('Complete Mendeley sign-in in the opened popup window.', 'info');
      }
    } catch (err) {
      onNotify(err instanceof Error ? err.message : 'Unable to start OAuth flow.', 'error');
    } finally {
      setIsBusy(false);
    }
  };

  const handleConnectBearer = async () => {
    const token = manualBearerToken.trim();
    if (!token) {
      onNotify('Paste a Mendeley bearer access token first.', 'warn');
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
      await loadCollections(token);
    } catch (err) {
      tokenStoreRef.current.clear();
      setIsConnected(false);
      onNotify(err instanceof Error ? err.message : 'Token verification failed.', 'error');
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
      const client = new MendeleyApiClient({ accessToken: () => getValidToken() });
      const docs = await client.listDocuments({
        folderId: selectedFolderId || undefined,
        groupId: selectedGroupId || undefined,
      });
      const groupName = groups.find((g) => g.id === selectedGroupId)?.name;
      const folderName = folders.find((f) => f.id === selectedFolderId)?.name;
      const parts = [groupName, folderName].filter(Boolean);
      const label =
        parts.length > 0 ? `Mendeley API (${parts.join(' / ')})` : 'Mendeley API (All)';
      onReplaceReferences(docs, label);
      onNotify(`Loaded ${docs.length} references from ${label}.`, 'success');
    } catch (err) {
      onNotify(
        err instanceof Error ? err.message : 'Failed to fetch Mendeley documents.',
        'error',
      );
    } finally {
      setIsBusy(false);
    }
  };

  const handleImportOffline = (mode: 'replace' | 'append') => {
    if (!offlineText.trim()) {
      onNotify('Paste RIS or BibTeX entries or upload a file first.', 'warn');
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

  const handleUploadOfflineFile = async (event: React.ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0];
    if (!file) return;
    try {
      const text = await readBrowserFileText(file);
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
    <div style={{ display: 'flex', flexDirection: 'column', gap: '1.1rem' }}>
      <div className="webapp-grid-two">
        <section className="webapp-card" aria-labelledby={`${uid}-oauth-title`}>
          <div className="webapp-header-row">
            <h2 id={`${uid}-oauth-title`} className="webapp-section-title">
              Mendeley API (OAuth 2.0 + PKCE)
            </h2>
            <div className="webapp-chip-row">
              {hasServerSecret && (
                <span className="webapp-badge webapp-badge-ok">✓ Server Secret Ready</span>
              )}
              <span
                className={`webapp-badge ${isConnected ? 'webapp-badge-ok' : 'webapp-badge-info'}`}
              >
                {isConnected ? '● Connected' : '○ Disconnected'}
              </span>
            </div>
          </div>
          <p className="webapp-muted">
            Connect your Mendeley Reference Manager account to fetch live Document UUIDs for native
            Mode 1 (Mendeley Cite v3) output. Tokens remain strictly in memory.
          </p>

          <div className="webapp-grid-two">
            <div className="webapp-field">
              <label htmlFor={`${uid}-client-id`}>Client ID</label>
              <input
                id={`${uid}-client-id`}
                className="webapp-input"
                type="text"
                autoComplete="off"
                value={oauthConfig.clientId}
                onChange={(e) =>
                  setOauthConfig((prev) => ({ ...prev, clientId: e.target.value }))
                }
                placeholder="e.g. 12345"
              />
            </div>
            <div className="webapp-field">
              <label htmlFor={`${uid}-client-secret`}>
                {hasServerSecret
                  ? 'Client Secret (optional — configured on server)'
                  : 'Client Secret (from Mendeley "Generate secret")'}
              </label>
              <input
                id={`${uid}-client-secret`}
                className="webapp-input"
                type="password"
                autoComplete="off"
                value={clientSecret}
                onChange={(e) => setClientSecret(e.target.value)}
                placeholder={hasServerSecret ? 'Using Vercel server secret' : 'In-memory only'}
              />
            </div>
          </div>

          <div className="webapp-grid-two">
            <div className="webapp-field">
              <label htmlFor={`${uid}-redirect-uri`}>Redirect URI</label>
              <input
                id={`${uid}-redirect-uri`}
                className="webapp-input"
                type="url"
                value={oauthConfig.redirectUri}
                onChange={(e) =>
                  setOauthConfig((prev) => ({ ...prev, redirectUri: e.target.value }))
                }
              />
            </div>
            <div className="webapp-field">
              <label htmlFor={`${uid}-proxy-url`}>Token Proxy Endpoint (CORS)</label>
              <input
                id={`${uid}-proxy-url`}
                className="webapp-input"
                type="text"
                value={oauthConfig.tokenProxyUrl}
                onChange={(e) =>
                  setOauthConfig((prev) => ({ ...prev, tokenProxyUrl: e.target.value }))
                }
              />
            </div>
          </div>

          <div className="webapp-btn-row">
            <button
              type="button"
              className="webapp-btn webapp-btn-primary"
              disabled={isBusy}
              onClick={() => void handleStartOAuth()}
            >
              Sign in with Mendeley
            </button>
            <button
              type="button"
              className="webapp-btn"
              onClick={() => {
                const demo = createSampleWebLibrary();
                onReplaceReferences(demo, 'Demo Mendeley Library (UUID Parity)');
                onNotify(`Loaded ${demo.length} sample Mendeley-UUID references.`, 'success');
              }}
            >
              Load Sample UUID Library
            </button>
            {isConnected && (
              <button
                type="button"
                className="webapp-btn webapp-btn-danger"
                onClick={handleDisconnect}
              >
                Disconnect
              </button>
            )}
          </div>

          <details>
            <summary className="webapp-muted" style={{ cursor: 'pointer', fontWeight: 600 }}>
              Manual auth code or session bearer token
            </summary>
            <div
              style={{
                display: 'flex',
                flexDirection: 'column',
                gap: '0.5rem',
                marginTop: '0.5rem',
              }}
            >
              <div className="webapp-field">
                <label htmlFor={`${uid}-auth-code`}>Authorization code</label>
                <input
                  id={`${uid}-auth-code`}
                  className="webapp-input"
                  type="text"
                  autoComplete="off"
                  value={pendingAuthCode}
                  onChange={(e) => setPendingAuthCode(e.target.value)}
                />
              </div>
              <button
                type="button"
                className="webapp-btn webapp-btn-sm"
                disabled={isBusy || !pendingAuthCode.trim()}
                onClick={() => void exchangeCode(pendingAuthCode)}
              >
                Exchange Code
              </button>
              <div className="webapp-field">
                <label htmlFor={`${uid}-bearer`}>Or short-lived Bearer access token</label>
                <input
                  id={`${uid}-bearer`}
                  className="webapp-input"
                  type="password"
                  autoComplete="off"
                  value={manualBearerToken}
                  onChange={(e) => setManualBearerToken(e.target.value)}
                />
              </div>
              <button
                type="button"
                className="webapp-btn webapp-btn-sm"
                disabled={isBusy || !manualBearerToken.trim()}
                onClick={() => void handleConnectBearer()}
              >
                Connect with Token
              </button>
            </div>
          </details>

          {isConnected && (
            <div style={{ display: 'flex', flexDirection: 'column', gap: '0.5rem' }}>
              <div className="webapp-grid-two">
                <div className="webapp-field">
                  <label htmlFor={`${uid}-group`}>Group (optional)</label>
                  <select
                    id={`${uid}-group`}
                    className="webapp-select"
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
                <div className="webapp-field">
                  <label htmlFor={`${uid}-folder`}>Collection / Folder (optional)</label>
                  <select
                    id={`${uid}-folder`}
                    className="webapp-select"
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
                className="webapp-btn webapp-btn-primary"
                disabled={isBusy}
                onClick={() => void handleLoadMendeleyDocs()}
              >
                Load Selected Collection
              </button>
            </div>
          )}
        </section>

        <section className="webapp-card" aria-labelledby={`${uid}-offline-title`}>
          <h2 id={`${uid}-offline-title`} className="webapp-section-title">
            Offline RIS / BibTeX Import
          </h2>
          <p className="webapp-muted">
            No API account? Export `.ris` or `.bib` from Mendeley, Zotero, or EndNote. Records
            without Mendeley UUIDs cleanly use Mode 2 (MCR-managed Standalone CSL).
          </p>
          <div className="webapp-grid-two">
            <div className="webapp-field">
              <label htmlFor={`${uid}-offline-file`}>Upload .ris or .bib file</label>
              <input
                id={`${uid}-offline-file`}
                className="webapp-input"
                type="file"
                accept=".ris,.bib,.txt"
                onChange={(e) => void handleUploadOfflineFile(e)}
              />
            </div>
            <div className="webapp-field">
              <label htmlFor={`${uid}-offline-fmt`}>Format</label>
              <select
                id={`${uid}-offline-fmt`}
                className="webapp-select"
                value={offlineFormat}
                onChange={(e) => setOfflineFormat(e.target.value as 'auto' | 'ris' | 'bibtex')}
              >
                <option value="auto">Auto-detect</option>
                <option value="ris">RIS</option>
                <option value="bibtex">BibTeX</option>
              </select>
            </div>
          </div>
          <div className="webapp-field">
            <label htmlFor={`${uid}-offline-text`}>Or paste RIS / BibTeX entries</label>
            <textarea
              id={`${uid}-offline-text`}
              className="webapp-textarea"
              value={offlineText}
              onChange={(e) => setOfflineText(e.target.value)}
              placeholder={'TY  - JOUR\nAU  - Smith, Jane\nTI  - Example study\nPY  - 2023\nER  -'}
            />
          </div>
          <div className="webapp-btn-row">
            <button
              type="button"
              className="webapp-btn webapp-btn-primary"
              onClick={() => handleImportOffline('replace')}
            >
              Import Library (Replace)
            </button>
            <button
              type="button"
              className="webapp-btn"
              onClick={() => handleImportOffline('append')}
            >
              Append Entries
            </button>
          </div>
        </section>
      </div>

      <section className="webapp-card" aria-labelledby={`${uid}-loaded-title`}>
        <div className="webapp-header-row">
          <h2 id={`${uid}-loaded-title`} className="webapp-section-title">
            Loaded References ({references.length})
          </h2>
          <div className="webapp-chip-row">
            <span
              className={`webapp-badge ${
                references.length > 0 && uuidCount === references.length
                  ? 'webapp-badge-ok'
                  : uuidCount > 0
                    ? 'webapp-badge-warn'
                    : 'webapp-badge-info'
              }`}
            >
              {references.length > 0 && uuidCount === references.length
                ? '✓ UUID Parity — Native Mode 1 Ready'
                : '⚠ Offline Records — Mode 2 Standalone CSL'}
            </span>
            <button
              type="button"
              className="webapp-btn webapp-btn-sm webapp-btn-primary"
              disabled={!hasManuscript || references.length === 0}
              onClick={onContinueToReview}
            >
              Continue to Review
            </button>
          </div>
        </div>
        <p className="webapp-muted">
          Source: {sourceLabel} · {uuidCount}/{references.length} verified Mendeley UUIDs
        </p>

        <div role="search" aria-label="Filter loaded references">
          <div className="webapp-field">
            <label htmlFor={`${uid}-search`}>Search references</label>
            <input
              id={`${uid}-search`}
              className="webapp-input"
              type="search"
              value={searchQuery}
              onChange={(e) => setSearchQuery(e.target.value)}
              placeholder="Filter by title, author surname, year, journal, DOI, or UUID…"
            />
          </div>
        </div>

        {filteredRefs.length === 0 ? (
          <p className="webapp-muted">No matching references loaded yet.</p>
        ) : (
          <div
            tabIndex={0}
            role="region"
            aria-labelledby={`${uid}-refs-caption`}
            className="webapp-table-wrapper"
          >
            <table
              className="webapp-table webapp-table-stacked"
              style={
                {
                  '--label-2': '"Authors / Year"',
                  '--label-3': '"Journal / DOI"',
                  '--label-4': '"Identity"',
                } as React.CSSProperties
              }
            >
              <caption id={`${uid}-refs-caption`}>Loaded CSL-JSON reference library</caption>
              <thead>
                <tr>
                  <th scope="col">Title</th>
                  <th scope="col">Authors / Year</th>
                  <th scope="col">Journal / DOI</th>
                  <th scope="col">Identity</th>
                </tr>
              </thead>
              <tbody>
                {filteredRefs.slice(0, 100).map((ref) => (
                  <tr key={ref.source_record_key}>
                    <th scope="row">{ref.csl.title ?? '(Untitled)'}</th>
                    <td>
                      {formatAuthors(ref)} ({getReferenceYear(ref.csl) ?? 'n.d.'})
                    </td>
                    <td>
                      <div>{ref.csl['container-title'] ?? '—'}</div>
                      {ref.doi && (
                        <a
                          className="webapp-doi-link"
                          href={`https://doi.org/${encodeURI(ref.doi)}`}
                          target="_blank"
                          rel="noopener noreferrer"
                        >
                          ↗ {ref.doi}
                        </a>
                      )}
                    </td>
                    <td>
                      <span
                        className={`webapp-badge ${
                          ref.mendeley_uuid ? 'webapp-badge-ok' : 'webapp-badge-warn'
                        }`}
                      >
                        {ref.mendeley_uuid ? '✓ Mendeley UUID' : `⚠ ${ref.source_kind}`}
                      </span>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </section>
    </div>
  );
}
