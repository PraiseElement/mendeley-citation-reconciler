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
  const fileInputRef = useRef<HTMLInputElement | null>(null);

  const [oauthConfig, setOauthConfig] = useState<StoredOAuthConfig>(loadStoredOAuthConfig);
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
      throw new Error('Not connected to Mendeley. Connect or provide a session token first.');
    }
    if (tokens.refreshToken && Date.now() > tokens.expiresAt - 60_000) {
      const refreshed = await refreshAccessToken(buildClientOAuthConfig(), tokens.refreshToken);
      store.setTokens(refreshed);
      return refreshed.accessToken;
    }
    return tokens.accessToken;
  };

  const createMendeleyClient = (accessTokenOverride?: string) =>
    new MendeleyApiClient({
      accessToken: accessTokenOverride ?? (() => getValidAccessToken()),
      apiProxyUrl: '/api/mendeley-proxy',
    });

  const loadGroupsAndFolders = async (accessTokenOverride?: string) => {
    const client = createMendeleyClient(accessTokenOverride);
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
      onNotify('Start Mendeley connection first so the PKCE verifier is available.', 'warn');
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
      const client = await loadGroupsAndFolders(tokens.accessToken);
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
      setAdvancedOpen(true);
      onNotify(
        'Enter your Mendeley Client ID under Advanced Settings before connecting.',
        'warn',
      );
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
                result.error?.message ?? 'Could not open Mendeley authorization dialog.',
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
          setAdvancedOpen(true);
          onNotify(
            'Popup was blocked. Allow popups or paste the authorization code under Advanced Settings.',
            'warn',
          );
        } else {
          onNotify('Complete Mendeley authorization in the opened window.', 'info');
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
      const client = createMendeleyClient();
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
    <div style={{ display: 'flex', flexDirection: 'column', gap: '0.68rem' }}>
      {/* Option 1: Offline RIS / BibTeX Reference Library (No Authentication Required) */}
      <section className="mcr-card" aria-labelledby={`${uid}-offline-heading`}>
        <div className="mcr-header-row">
          <h2 id={`${uid}-offline-heading`} className="mcr-section-title">
            Offline Reference Library (RIS / BibTeX)
          </h2>
          <span className="mcr-badge mcr-badge-info">No sign-in needed</span>
        </div>
        <p className="mcr-muted">
          Import <code>.ris</code> or <code>.bib</code> exports directly. Offline libraries use Mode
          2 (MCR-managed Standalone CSL) style switching.
        </p>

        <div className="mcr-grid-two">
          <div className="mcr-field">
            <label htmlFor={`${uid}-file`}>Reference file (.ris, .bib)</label>
            <input
              ref={fileInputRef}
              id={`${uid}-file`}
              className="visually-hidden"
              type="file"
              accept=".ris,.bib,.txt"
              onChange={(e) => void handleUploadFile(e)}
            />
            <button
              type="button"
              className="mcr-btn mcr-btn-primary"
              style={{ width: '100%' }}
              onClick={() => fileInputRef.current?.click()}
            >
              <UploadIcon size={13} />
              <span>Import .ris / .bib File</span>
            </button>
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

        <details className="mcr-ui-disclosure">
          <summary>
            <span>Paste RIS or BibTeX entries manually</span>
            <ChevronDownIcon size={13} className="mcr-ui-disclosure-chevron" />
          </summary>
          <div className="mcr-ui-disclosure-body">
            <div className="mcr-field">
              <label htmlFor={`${uid}-paste`}>RIS / BibTeX text</label>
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
                className="mcr-btn mcr-btn-primary mcr-btn-sm"
                onClick={() => handleImportOfflineText('replace')}
              >
                Import Library (Replace)
              </button>
              <button
                type="button"
                className="mcr-btn mcr-btn-sm"
                onClick={() => handleImportOfflineText('append')}
              >
                Append Entries
              </button>
            </div>
          </div>
        </details>
      </section>

      {/* Option 2: Direct Mendeley Reference Manager Integration */}
      <section className="mcr-card" aria-labelledby={`${uid}-mendeley-heading`}>
        <div className="mcr-header-row">
          <h2 id={`${uid}-mendeley-heading`} className="mcr-section-title">
            Mendeley Reference Manager
          </h2>
          <div className="mcr-chip-row">
            {hasServerSecret && (
              <span className="mcr-badge mcr-badge-success">
                <CheckIcon size={11} />
                <span>Server Ready</span>
              </span>
            )}
            <span className={`mcr-badge ${isConnected ? 'mcr-badge-success' : 'mcr-badge-info'}`}>
              <StatusDotIcon size={7} />
              <span>{isConnected ? 'Connected' : 'Not Connected'}</span>
            </span>
          </div>
        </div>
        <p className="mcr-muted">
          Optional direct sync for live Mendeley Document UUIDs and native Mode 1 (Mendeley Cite v3)
          fields.
        </p>

        <div className="mcr-btn-row">
          <button
            type="button"
            className="mcr-btn mcr-btn-primary"
            disabled={isBusy}
            onClick={() => void handleStartOAuth()}
          >
            <LinkIcon size={13} />
            <span>{isBusy ? 'Connecting…' : 'Connect to Mendeley'}</span>
          </button>
          {isConnected && (
            <button
              type="button"
              className="mcr-btn mcr-btn-danger mcr-btn-sm"
              onClick={handleDisconnect}
            >
              Disconnect
            </button>
          )}
        </div>

        {isConnected && (
          <div className="mcr-item-box">
            <div className="mcr-grid-two">
              <div className="mcr-field">
                <label htmlFor={`${uid}-group`}>Group</label>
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
                <label htmlFor={`${uid}-folder`}>Collection</label>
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
              className="mcr-btn mcr-btn-primary mcr-btn-sm"
              disabled={isBusy}
              onClick={() => void handleLoadMendeleyDocs()}
            >
              {isBusy ? 'Loading…' : 'Load Selected Collection'}
            </button>
          </div>
        )}

        <MendeleyCredentialHelp redirectUri={oauthConfig.redirectUri} />

        <details
          className="mcr-ui-disclosure"
          open={advancedOpen}
          onToggle={(e) => setAdvancedOpen((e.currentTarget as HTMLDetailsElement).open)}
        >
          <summary>
            <span style={{ display: 'inline-flex', alignItems: 'center', gap: '0.32rem' }}>
              <SlidersIcon size={12} />
              <span>Advanced Settings</span>
            </span>
            <ChevronDownIcon size={13} className="mcr-ui-disclosure-chevron" />
          </summary>
          <div className="mcr-ui-disclosure-body">
            <div className="mcr-field">
              <label htmlFor={`${uid}-client-id`}>Mendeley Client ID</label>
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
              <label htmlFor={`${uid}-client-secret`}>
                {hasServerSecret
                  ? 'Client Secret (optional — configured on server)'
                  : 'Client Secret (session memory only, never stored)'}
              </label>
              <input
                id={`${uid}-client-secret`}
                className="mcr-input"
                type="password"
                autoComplete="off"
                value={clientSecret}
                onChange={(e) => setClientSecret(e.target.value)}
                placeholder={hasServerSecret ? 'Using server secret' : 'In-memory only'}
              />
            </div>

            <div className="mcr-field">
              <label htmlFor={`${uid}-redirect-uri`}>Redirect URI</label>
              <div style={{ display: 'flex', gap: '0.3rem' }}>
                <input
                  id={`${uid}-redirect-uri`}
                  className="mcr-input"
                  type="url"
                  value={oauthConfig.redirectUri}
                  onChange={(e) =>
                    setOauthConfig((prev) => ({ ...prev, redirectUri: e.target.value }))
                  }
                />
                <button
                  type="button"
                  className="mcr-btn mcr-btn-sm"
                  title="Copy Redirect URI"
                  onClick={() => void handleCopyRedirectUri()}
                >
                  <CopyIcon size={12} />
                </button>
              </div>
            </div>

            <div className="mcr-field">
              <label htmlFor={`${uid}-proxy-url`}>Token Proxy Endpoint</label>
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

            <div className="mcr-field">
              <label htmlFor={`${uid}-auth-code`}>Manual authorization code</label>
              <div style={{ display: 'flex', gap: '0.3rem' }}>
                <input
                  id={`${uid}-auth-code`}
                  className="mcr-input"
                  type="text"
                  autoComplete="off"
                  value={pendingAuthCode}
                  onChange={(e) => setPendingAuthCode(e.target.value)}
                />
                <button
                  type="button"
                  className="mcr-btn mcr-btn-sm"
                  disabled={isBusy || !pendingAuthCode.trim()}
                  onClick={() => void exchangeCode(pendingAuthCode)}
                >
                  Exchange
                </button>
              </div>
            </div>

            <div className="mcr-field">
              <label htmlFor={`${uid}-bearer`}>Manual Bearer token</label>
              <div style={{ display: 'flex', gap: '0.3rem' }}>
                <input
                  id={`${uid}-bearer`}
                  className="mcr-input"
                  type="password"
                  autoComplete="off"
                  value={manualBearerToken}
                  onChange={(e) => setManualBearerToken(e.target.value)}
                />
                <button
                  type="button"
                  className="mcr-btn mcr-btn-sm"
                  disabled={isBusy || !manualBearerToken.trim()}
                  onClick={() => void handleUseManualToken()}
                >
                  Verify
                </button>
              </div>
            </div>
          </div>
        </details>
      </section>

      {/* Loaded Reference Library */}
      <section className="mcr-card" aria-labelledby={`${uid}-loaded-heading`}>
        <div className="mcr-header-row">
          <h2 id={`${uid}-loaded-heading`} className="mcr-section-title">
            Loaded References ({references.length})
          </h2>
          {references.length > 0 && (
            <span
              className={`mcr-badge ${
                uuidCount === references.length ? 'mcr-badge-success' : 'mcr-badge-warn'
              }`}
            >
              {uuidCount === references.length ? (
                <>
                  <CheckCircleIcon size={11} />
                  <span>UUID Parity (Mode 1)</span>
                </>
              ) : (
                <>
                  <AlertTriangleIcon size={11} />
                  <span>
                    {uuidCount}/{references.length} UUIDs
                  </span>
                </>
              )}
            </span>
          )}
        </div>
        <p className="mcr-muted">Source: {librarySourceLabel}</p>

        <div role="search" aria-label="Filter loaded references">
          <div className="mcr-field">
            <label htmlFor={`${uid}-ref-search`} className="visually-hidden">
              Search library
            </label>
            <div className="mcr-search-wrap">
              <SearchIcon size={13} className="mcr-search-icon" />
              <input
                id={`${uid}-ref-search`}
                className="mcr-input mcr-input-search"
                type="search"
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
                placeholder="Search title, author, year, or DOI…"
              />
            </div>
          </div>
        </div>

        {references.length === 0 ? (
          <div className="mcr-empty-state">
            No references loaded yet. Import a RIS/BibTeX file or connect Mendeley above.
          </div>
        ) : filteredReferences.length === 0 ? (
          <div className="mcr-empty-state">No loaded references match &ldquo;{searchQuery}&rdquo;.</div>
        ) : (
          <ul className="mcr-list">
            {filteredReferences.slice(0, 60).map((ref) => (
              <li key={ref.source_record_key} className="mcr-ref-row">
                <div style={{ fontWeight: 600, wordBreak: 'break-word' }}>
                  {ref.csl.title ?? '(Untitled reference)'}
                </div>
                <div className="mcr-muted">
                  {formatReferenceAuthors(ref)} ({getReferenceYear(ref.csl) ?? 'n.d.'})
                  {ref.csl['container-title'] ? ` · ${ref.csl['container-title']}` : ''}
                </div>
                <div className="mcr-chip-row" style={{ marginTop: '0.15rem' }}>
                  <span
                    className={`mcr-badge ${
                      ref.mendeley_uuid ? 'mcr-badge-success' : 'mcr-badge-info'
                    }`}
                  >
                    {ref.mendeley_uuid ? (
                      <>
                        <CheckIcon size={10} />
                        <span>UUID</span>
                      </>
                    ) : (
                      <span>{ref.source_kind}</span>
                    )}
                  </span>
                  {ref.doi && (
                    <a
                      className="mcr-doi-link"
                      href={`https://doi.org/${encodeURI(ref.doi)}`}
                      target="_blank"
                      rel="noopener noreferrer"
                    >
                      <span>{ref.doi}</span>
                      <ExternalLinkIcon size={10} />
                    </a>
                  )}
                </div>
              </li>
            ))}
          </ul>
        )}
      </section>
    </div>
  );
}
