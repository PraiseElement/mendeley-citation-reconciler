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
import {
  AlertTriangleIcon,
  CheckCircleIcon,
  CheckIcon,
  ChevronDownIcon,
  CopyIcon,
  ExternalLinkIcon,
  LinkIcon,
  MendeleyCredentialHelp,
  SearchIcon,
  SlidersIcon,
  StatusDotIcon,
  UploadIcon,
} from '@mcr/ui';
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
  const offlineFileRef = useRef<HTMLInputElement | null>(null);

  const [oauthConfig, setOauthConfig] = useState<StoredWebOAuthConfig>(loadStoredConfig);
  const [clientSecret, setClientSecret] = useState('');
  const [hasServerSecret, setHasServerSecret] = useState(false);
  const [advancedOpen, setAdvancedOpen] = useState(false);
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
        // Running without serverless endpoint.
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
      throw new Error('Not connected to Mendeley. Connect or provide a session token first.');
    }
    if (tokens.refreshToken && Date.now() > tokens.expiresAt - 60_000) {
      const refreshed = await refreshAccessToken(buildOAuthConfig(), tokens.refreshToken);
      store.setTokens(refreshed);
      return refreshed.accessToken;
    }
    return tokens.accessToken;
  };

  const createMendeleyClient = (tokenOverride?: string) =>
    new MendeleyApiClient({
      accessToken: tokenOverride ?? (() => getValidToken()),
      apiProxyUrl: '/api/mendeley-proxy',
    });

  const loadCollections = async (tokenOverride?: string) => {
    const client = createMendeleyClient(tokenOverride);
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
    return client;
  };

  const exchangeCode = async (code: string, returnedState?: string) => {
    if (!pkceRef.current) {
      onNotify('Start Mendeley connection first to generate a PKCE verifier.', 'warn');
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
      const client = await loadCollections(tokens.accessToken);
      if (references.length === 0) {
        const docs = await client.listDocuments();
        if (docs.length > 0) {
          onReplaceReferences(docs, 'Mendeley API (All)');
          onNotify(
            `Connected to Mendeley and loaded ${docs.length} references with live Document UUIDs.`,
            'success',
          );
        }
      }
    } catch (err) {
      onNotify(err instanceof Error ? err.message : 'OAuth token exchange failed.', 'error');
    } finally {
      setIsBusy(false);
    }
  };

  const handleStartOAuth = async () => {
    if (!oauthConfig.clientId.trim()) {
      setAdvancedOpen(true);
      onNotify(
        'Enter your Mendeley App Client ID under Advanced Settings before connecting.',
        'warn',
      );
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
        setAdvancedOpen(true);
        onNotify(
          'Popup blocked by browser. Allow popups or paste the authorization code under Advanced Settings.',
          'warn',
        );
      } else {
        onNotify('Complete Mendeley authorization in the opened window.', 'info');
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
      const client = createMendeleyClient();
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

  const handleCopyRedirectUri = async () => {
    try {
      if (navigator.clipboard?.writeText) {
        await navigator.clipboard.writeText(oauthConfig.redirectUri);
        onNotify('Copied Redirect URI to clipboard.', 'info');
      }
    } catch {
      // Ignore clipboard permission errors.
    }
  };

  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: '1rem' }}>
      <div className="webapp-grid-two">
        {/* Option 1: Offline RIS / BibTeX Import (No Authentication Required) */}
        <section className="webapp-card" aria-labelledby={`${uid}-offline-title`}>
          <div className="webapp-header-row">
            <h2 id={`${uid}-offline-title`} className="webapp-section-title">
              Offline Reference Import (RIS / BibTeX)
            </h2>
            <span className="webapp-badge webapp-badge-info">No account required</span>
          </div>
          <p className="webapp-muted">
            Import exported <code>.ris</code> or <code>.bib</code> files from Mendeley, Zotero, or
            EndNote. Records without Mendeley UUIDs use Mode 2 (MCR-managed Standalone CSL).
          </p>

          <div className="webapp-grid-two">
            <div className="webapp-field">
              <label htmlFor={`${uid}-offline-file`}>Import from file (.ris, .bib)</label>
              <input
                ref={offlineFileRef}
                id={`${uid}-offline-file`}
                className="visually-hidden"
                type="file"
                accept=".ris,.bib,.txt"
                onChange={(e) => void handleUploadOfflineFile(e)}
              />
              <button
                type="button"
                className="webapp-btn"
                style={{ justifyContent: 'flex-start' }}
                onClick={() => offlineFileRef.current?.click()}
              >
                <UploadIcon size={14} />
                <span>Choose .ris or .bib File</span>
              </button>
            </div>
            <div className="webapp-field">
              <label htmlFor={`${uid}-offline-fmt`}>Import format</label>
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

        {/* Option 2: Direct Mendeley API Integration */}
        <section className="webapp-card" aria-labelledby={`${uid}-oauth-title`}>
          <div className="webapp-header-row">
            <h2 id={`${uid}-oauth-title`} className="webapp-section-title">
              Mendeley Reference Manager
            </h2>
            <div className="webapp-chip-row">
              {hasServerSecret && (
                <span className="webapp-badge webapp-badge-ok">
                  <CheckIcon size={12} />
                  <span>Server Configured</span>
                </span>
              )}
              <span
                className={`webapp-badge ${isConnected ? 'webapp-badge-ok' : 'webapp-badge-info'}`}
              >
                <StatusDotIcon size={7} />
                <span>{isConnected ? 'Connected' : 'Not Connected'}</span>
              </span>
            </div>
          </div>
          <p className="webapp-muted">
            Optional direct connection via Mendeley OAuth 2.0 + PKCE. Retrieves your collections
            with live Document UUIDs for native Mendeley Cite v3 output. Session tokens stay
            strictly in memory.
          </p>

          <div className="webapp-btn-row">
            <button
              type="button"
              className="webapp-btn webapp-btn-primary"
              disabled={isBusy}
              onClick={() => void handleStartOAuth()}
            >
              <LinkIcon size={14} />
              <span>{isBusy ? 'Connecting…' : 'Connect to Mendeley'}</span>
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

          {isConnected && (
            <div className="webapp-item-box">
              <div className="webapp-grid-two">
                <div className="webapp-field">
                  <label htmlFor={`${uid}-group`}>Group</label>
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
                  <label htmlFor={`${uid}-folder`}>Collection / Folder</label>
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
              <div>
                <button
                  type="button"
                  className="webapp-btn webapp-btn-primary webapp-btn-sm"
                  disabled={isBusy}
                  onClick={() => void handleLoadMendeleyDocs()}
                >
                  {isBusy ? 'Loading Collection…' : 'Load Selected Collection'}
                </button>
              </div>
            </div>
          )}

          <MendeleyCredentialHelp redirectUri={oauthConfig.redirectUri} />

          <details
            className="mcr-ui-disclosure"
            open={advancedOpen}
            onToggle={(e) => setAdvancedOpen((e.currentTarget as HTMLDetailsElement).open)}
          >
            <summary>
              <span style={{ display: 'inline-flex', alignItems: 'center', gap: '0.35rem' }}>
                <SlidersIcon size={13} />
                <span>Advanced Settings (Client ID, Secret &amp; Manual Token)</span>
              </span>
              <ChevronDownIcon className="mcr-ui-disclosure-chevron" />
            </summary>
            <div className="mcr-ui-disclosure-body">
              <div className="webapp-grid-two">
                <div className="webapp-field">
                  <label htmlFor={`${uid}-client-id`}>Mendeley Client ID</label>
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
                      : 'Client Secret (in-memory only, never stored)'}
                  </label>
                  <input
                    id={`${uid}-client-secret`}
                    className="webapp-input"
                    type="password"
                    autoComplete="off"
                    value={clientSecret}
                    onChange={(e) => setClientSecret(e.target.value)}
                    placeholder={hasServerSecret ? 'Using server secret' : 'Session memory only'}
                  />
                </div>
              </div>

              <div className="webapp-grid-two">
                <div className="webapp-field">
                  <label htmlFor={`${uid}-redirect-uri`}>Redirect URI</label>
                  <div style={{ display: 'flex', gap: '0.35rem' }}>
                    <input
                      id={`${uid}-redirect-uri`}
                      className="webapp-input"
                      type="url"
                      value={oauthConfig.redirectUri}
                      onChange={(e) =>
                        setOauthConfig((prev) => ({ ...prev, redirectUri: e.target.value }))
                      }
                    />
                    <button
                      type="button"
                      className="webapp-btn webapp-btn-sm"
                      title="Copy Redirect URI"
                      onClick={() => void handleCopyRedirectUri()}
                    >
                      <CopyIcon size={13} />
                    </button>
                  </div>
                </div>
                <div className="webapp-field">
                  <label htmlFor={`${uid}-proxy-url`}>Token Proxy Endpoint</label>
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

              <div className="webapp-grid-two">
                <div className="webapp-field">
                  <label htmlFor={`${uid}-auth-code`}>Manual authorization code</label>
                  <div style={{ display: 'flex', gap: '0.35rem' }}>
                    <input
                      id={`${uid}-auth-code`}
                      className="webapp-input"
                      type="text"
                      autoComplete="off"
                      value={pendingAuthCode}
                      onChange={(e) => setPendingAuthCode(e.target.value)}
                      placeholder="Paste code if popup blocked"
                    />
                    <button
                      type="button"
                      className="webapp-btn webapp-btn-sm"
                      disabled={isBusy || !pendingAuthCode.trim()}
                      onClick={() => void exchangeCode(pendingAuthCode)}
                    >
                      Exchange
                    </button>
                  </div>
                </div>
                <div className="webapp-field">
                  <label htmlFor={`${uid}-bearer`}>Manual session Bearer token</label>
                  <div style={{ display: 'flex', gap: '0.35rem' }}>
                    <input
                      id={`${uid}-bearer`}
                      className="webapp-input"
                      type="password"
                      autoComplete="off"
                      value={manualBearerToken}
                      onChange={(e) => setManualBearerToken(e.target.value)}
                      placeholder="Short-lived token"
                    />
                    <button
                      type="button"
                      className="webapp-btn webapp-btn-sm"
                      disabled={isBusy || !manualBearerToken.trim()}
                      onClick={() => void handleConnectBearer()}
                    >
                      Verify
                    </button>
                  </div>
                </div>
              </div>
            </div>
          </details>
        </section>
      </div>

      {/* High-Density Bibliographic Reference Table */}
      <section className="webapp-card" aria-labelledby={`${uid}-loaded-title`}>
        <div className="webapp-header-row">
          <div>
            <h2 id={`${uid}-loaded-title`} className="webapp-section-title">
              Loaded References ({references.length})
            </h2>
            <p className="webapp-muted">
              Source: <strong>{sourceLabel}</strong> · {uuidCount} of {references.length} verified
              Mendeley UUIDs
            </p>
          </div>
          <div className="webapp-chip-row">
            {references.length > 0 && (
              <span
                className={`webapp-badge ${
                  uuidCount === references.length ? 'webapp-badge-ok' : 'webapp-badge-warn'
                }`}
              >
                {uuidCount === references.length ? (
                  <>
                    <CheckCircleIcon size={13} />
                    <span>UUID Parity — Native Mode 1 Ready</span>
                  </>
                ) : (
                  <>
                    <AlertTriangleIcon size={13} />
                    <span>Offline Records — Mode 2 Standalone CSL</span>
                  </>
                )}
              </span>
            )}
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

        <div role="search" aria-label="Filter loaded references">
          <div className="webapp-field">
            <label htmlFor={`${uid}-search`} className="visually-hidden">
              Search references
            </label>
            <div className="webapp-search-wrap">
              <SearchIcon size={15} className="webapp-search-icon" />
              <input
                id={`${uid}-search`}
                className="webapp-input webapp-input-search"
                type="search"
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
                placeholder="Search by author surname, year, title, journal, DOI, or UUID…"
              />
            </div>
          </div>
        </div>

        {references.length === 0 ? (
          <div className="webapp-empty-state">
            No references loaded yet. Import a RIS or BibTeX library on the left, or connect to
            Mendeley Reference Manager on the right.
          </div>
        ) : filteredRefs.length === 0 ? (
          <div className="webapp-empty-state">
            No loaded references match &ldquo;{searchQuery}&rdquo;.
          </div>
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
                  '--label-4': '"Source / UUID"',
                } as React.CSSProperties
              }
            >
              <caption id={`${uid}-refs-caption`}>
                Showing {Math.min(filteredRefs.length, 150)} of {filteredRefs.length} matching
                references
              </caption>
              <thead>
                <tr>
                  <th scope="col">Title</th>
                  <th scope="col">Authors &amp; Year</th>
                  <th scope="col">Journal &amp; DOI</th>
                  <th scope="col">Identifier</th>
                </tr>
              </thead>
              <tbody>
                {filteredRefs.slice(0, 150).map((ref) => (
                  <tr key={ref.source_record_key}>
                    <th scope="row">{ref.csl.title ?? '(Untitled)'}</th>
                    <td style={{ whiteSpace: 'nowrap' }}>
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
                          <span>{ref.doi}</span>
                          <ExternalLinkIcon size={11} />
                        </a>
                      )}
                    </td>
                    <td>
                      <span
                        className={`webapp-badge ${
                          ref.mendeley_uuid ? 'webapp-badge-ok' : 'webapp-badge-info'
                        }`}
                      >
                        {ref.mendeley_uuid ? (
                          <>
                            <CheckIcon size={11} />
                            <span>Mendeley UUID</span>
                          </>
                        ) : (
                          <span>{ref.source_kind}</span>
                        )}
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
