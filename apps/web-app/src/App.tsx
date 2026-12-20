import { useEffect, useMemo, useState } from 'react';
import {
  applyReconciledCitationsToDocx,
  reconcileCitations,
  StaleDocumentChecksumError,
  switchDocxCitationStyle,
  type ApplyReconciledCitationsResult,
  type BibliographyHandlingOption,
  type CanonicalReference,
  type CitationAdapterMode,
  type OccurrenceReconciliationResult,
  type SwitchStyleResult,
} from '@mcr/core';
import { ManuscriptDropzone } from './components/ManuscriptDropzone.js';
import {
  WebExportAndStylePanel,
  type WebExportPayload,
} from './components/WebExportAndStylePanel.js';
import { WebLibraryPanel } from './components/WebLibraryPanel.js';
import { WebReviewWorkspace } from './components/WebReviewWorkspace.js';
import {
  createSampleWebLibrary,
  createSampleWebManuscriptDocx,
  loadWebManuscriptSession,
  readBrowserFileBytes,
  type WebManuscriptSession,
} from './state/manuscriptSession.js';
import {
  batchApproveWebDedupGroup,
  buildInitialWebDecisions,
  buildWebConversionPayload,
  selectWebCandidate,
  setWebOccurrenceAction,
  type WebDecisionMap,
} from './state/reviewDecisions.js';

export type WebAppTab = 'upload' | 'library' | 'review' | 'export';
export type ThemePreference = 'system' | 'light' | 'dark';

export interface WebAppProps {
  initialTab?: WebAppTab;
  initialReferences?: CanonicalReference[];
  onExport?: (payload: WebExportPayload) => void;
}

interface Notice {
  text: string;
  kind: 'info' | 'success' | 'warn' | 'error';
}

function downloadOriginalFile(bytes: Uint8Array, fileName: string): void {
  if (typeof URL === 'undefined' || typeof URL.createObjectURL !== 'function') return;
  const copy = new Uint8Array(bytes);
  const url = URL.createObjectURL(
    new Blob([copy], {
      type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    }),
  );
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => {
    try {
      URL.revokeObjectURL(url);
    } catch {
      // Ignore revoke errors.
    }
  }, 500);
}

export function WebApp({
  initialTab = 'upload',
  initialReferences = [],
  onExport,
}: WebAppProps) {
  const [tab, setTab] = useState<WebAppTab>(initialTab);
  const [theme, setTheme] = useState<ThemePreference>('system');
  const [session, setSession] = useState<WebManuscriptSession | null>(null);
  const [references, setReferences] = useState<CanonicalReference[]>(initialReferences);
  const [sourceLabel, setSourceLabel] = useState<string>(
    initialReferences.length > 0 ? 'Preloaded library' : 'None loaded',
  );

  const [results, setResults] = useState<OccurrenceReconciliationResult[]>([]);
  const [decisions, setDecisions] = useState<WebDecisionMap>({});
  const [focusedParagraphIndex, setFocusedParagraphIndex] = useState<number | null>(null);

  const [adapterMode, setAdapterMode] = useState<CitationAdapterMode | 'auto'>('auto');
  const [styleId, setStyleId] = useState<string>('apa');
  const [bibliographyOption, setBibliographyOption] =
    useState<BibliographyHandlingOption>('replace-plain-text');

  const [lastConvertResult, setLastConvertResult] =
    useState<ApplyReconciledCitationsResult | null>(null);
  const [lastStyleResult, setLastStyleResult] = useState<SwitchStyleResult | null>(null);
  const [staleError, setStaleError] = useState<string | null>(null);

  const [isLoading, setIsLoading] = useState(false);
  const [isBusy, setIsBusy] = useState(false);
  const [notice, setNotice] = useState<Notice | null>(null);

  useEffect(() => {
    if (typeof document === 'undefined') return;
    if (theme === 'system') {
      document.documentElement.removeAttribute('data-theme');
    } else {
      document.documentElement.setAttribute('data-theme', theme);
    }
  }, [theme]);

  const notify = (text: string, kind: Notice['kind']) => {
    setNotice({ text, kind });
  };

  const conversionPayload = useMemo(
    () => buildWebConversionPayload(results, decisions),
    [results, decisions],
  );

  const runReconciliation = (nextSession: WebManuscriptSession, nextRefs: CanonicalReference[]) => {
    if (nextRefs.length === 0) {
      setResults([]);
      setDecisions({});
      return;
    }
    const reconciled = reconcileCitations(nextSession.extraction.occurrences, nextRefs);
    setResults(reconciled);
    setDecisions(buildInitialWebDecisions(reconciled));
  };

  const handleSelectDocxFile = async (file: File) => {
    setIsLoading(true);
    setStaleError(null);
    try {
      const bytes = await readBrowserFileBytes(file);
      const nextSession = await loadWebManuscriptSession(bytes, file.name);
      setSession(nextSession);
      setLastConvertResult(null);
      setLastStyleResult(null);
      setFocusedParagraphIndex(null);
      runReconciliation(nextSession, references);
      notify(
        `Loaded "${file.name}" (${nextSession.extraction.occurrences.length} plain-text citations detected, SHA-256 ${nextSession.sha256.slice(0, 12)}…).`,
        'success',
      );
    } catch (err) {
      notify(err instanceof Error ? err.message : 'Failed to parse .docx manuscript.', 'error');
    } finally {
      setIsLoading(false);
    }
  };

  const handleLoadDemo = async () => {
    setIsLoading(true);
    setStaleError(null);
    try {
      const demoBytes = await createSampleWebManuscriptDocx();
      const demoRefs = createSampleWebLibrary();
      const nextSession = await loadWebManuscriptSession(demoBytes, 'demo-oncology-review.docx');
      setSession(nextSession);
      setReferences(demoRefs);
      setSourceLabel('Demo Mendeley Library (UUID Parity)');
      setLastConvertResult(null);
      setLastStyleResult(null);
      setFocusedParagraphIndex(null);
      runReconciliation(nextSession, demoRefs);
      notify(
        `Loaded demo manuscript (${nextSession.extraction.occurrences.length} citations) and ${demoRefs.length} Mendeley-UUID references.`,
        'success',
      );
    } catch (err) {
      notify(err instanceof Error ? err.message : 'Failed to create demo manuscript.', 'error');
    } finally {
      setIsLoading(false);
    }
  };

  const handleReplaceReferences = (refs: CanonicalReference[], label: string) => {
    setReferences(refs);
    setSourceLabel(label);
    setLastConvertResult(null);
    setLastStyleResult(null);
    if (session) {
      runReconciliation(session, refs);
    }
  };

  const handleAppendReferences = (refs: CanonicalReference[], label: string) => {
    const existing = new Set(references.map((r) => r.source_record_key));
    const merged = [...references];
    for (const ref of refs) {
      if (!existing.has(ref.source_record_key)) {
        merged.push(ref);
      }
    }
    setReferences(merged);
    setSourceLabel(`${sourceLabel} + ${label}`);
    setLastConvertResult(null);
    setLastStyleResult(null);
    if (session) {
      runReconciliation(session, merged);
    }
  };

  const handleFocusParagraph = (paragraphIndex: number) => {
    setFocusedParagraphIndex(paragraphIndex);
    const el = document.getElementById(`mcr-preview-p-${paragraphIndex}`);
    if (el && typeof el.scrollIntoView === 'function') {
      el.scrollIntoView({ behavior: 'smooth', block: 'center' });
    }
    notify(`Highlighted paragraph ${paragraphIndex + 1} in manuscript preview.`, 'info');
  };

  const handleSelectCandidate = (
    occurrenceId: string,
    itemIndex: number,
    ref: CanonicalReference,
  ) => {
    setDecisions((prev) => selectWebCandidate(prev, occurrenceId, itemIndex, ref));
  };

  const handleSetAction = (occurrenceId: string, action: 'approve' | 'skip') => {
    setDecisions((prev) => setWebOccurrenceAction(prev, occurrenceId, action));
  };

  const handleBulkSetAction = (mode: 'approve-all-matched' | 'reset-auto-only') => {
    if (mode === 'reset-auto-only') {
      setDecisions(buildInitialWebDecisions(results));
      notify('Reset decisions to strictly high-confidence auto-approved citations.', 'info');
      return;
    }
    setDecisions((prev) => {
      const next: WebDecisionMap = { ...prev };
      let count = 0;
      for (const res of results) {
        const cur = next[res.occurrence.occurrenceId];
        if (!cur) continue;
        const hasAll = res.itemResults.every((ir) => Boolean(cur.selectedRefByItemIndex[ir.itemIndex]));
        if (hasAll) {
          next[res.occurrence.occurrenceId] = { ...cur, action: 'approve', userConfirmed: true };
          count += 1;
        }
      }
      notify(`Approved top candidates across ${count} matched citation occurrences.`, 'success');
      return next;
    });
  };

  const handleBatchApproveGroup = (occurrenceId: string) => {
    const outcome = batchApproveWebDedupGroup(results, decisions, occurrenceId);
    setDecisions(outcome.decisions);
    notify(
      `Applied selected match to ${outcome.affectedOccurrenceIds.length} identical occurrences (paragraphs ${outcome.affectedParagraphNumbers.join(', ')}).`,
      'success',
    );
  };

  const handleConvert = async () => {
    if (!session) {
      notify('Upload a .docx manuscript first.', 'warn');
      return;
    }
    if (conversionPayload.approved.length === 0) {
      notify('Approve at least one citation before converting.', 'warn');
      return;
    }
    setIsBusy(true);
    setStaleError(null);
    try {
      const result = await applyReconciledCitationsToDocx({
        originalBytes: session.originalBytes,
        expectedSourceSha256: session.sha256,
        decisions: conversionPayload.approved,
        skippedOccurrences: conversionPayload.skipped,
        styleId,
        locale: 'en-US',
        adapterMode,
        bibliographyOption,
      });
      setLastConvertResult(result);
      setLastStyleResult(null);
      notify(
        `Converted ${result.auditReport.totalConverted} citations (${result.managedLabel}). Preservation ${result.preservation.passed ? 'passed' : 'reported issues'}.`,
        result.preservation.passed ? 'success' : 'warn',
      );
    } catch (err) {
      if (err instanceof StaleDocumentChecksumError) {
        setStaleError(err.message);
        notify('Document checksum mismatch. Please reload and rescan.', 'error');
      } else {
        notify(err instanceof Error ? err.message : 'Conversion failed.', 'error');
      }
    } finally {
      setIsBusy(false);
    }
  };

  const handleRescan = async () => {
    if (!session) return;
    setIsLoading(true);
    setStaleError(null);
    try {
      const refreshed = await loadWebManuscriptSession(session.originalBytes, session.fileName);
      setSession(refreshed);
      runReconciliation(refreshed, references);
      setLastConvertResult(null);
      setLastStyleResult(null);
      notify('Rescanned immutable source snapshot.', 'success');
    } catch (err) {
      notify(err instanceof Error ? err.message : 'Rescan failed.', 'error');
    } finally {
      setIsLoading(false);
    }
  };

  const handleSwitchStyle = async (targetStyleId: string) => {
    const sourceBytes = lastStyleResult?.updatedBytes ?? lastConvertResult?.reconciledBytes;
    if (!sourceBytes) {
      notify('Convert citations first before switching styles.', 'warn');
      return;
    }
    setIsBusy(true);
    try {
      const switched = await switchDocxCitationStyle(sourceBytes, targetStyleId, {
        locale: 'en-US',
      });
      setStyleId(targetStyleId);
      setLastStyleResult(switched);
      notify(
        `Switched citation style to ${targetStyleId} (${switched.updatedCitationCount} citations updated).`,
        'success',
      );
    } catch (err) {
      notify(err instanceof Error ? err.message : 'Style switch failed.', 'error');
    } finally {
      setIsBusy(false);
    }
  };

  return (
    <div className="webapp-shell">
      <a href="#webapp-main-title" className="skip-link">
        Skip to main content
      </a>

      <header className="webapp-header">
        <div className="webapp-header-inner">
          <div className="webapp-header-row">
            <div className="webapp-brand-lockup">
              <span className="webapp-brand-mark" aria-hidden="true">
                <svg width="24" height="24" viewBox="0 0 28 28" fill="none">
                  <circle
                    cx="14"
                    cy="14"
                    r="11"
                    stroke="#e6b05c"
                    strokeWidth="1.2"
                    strokeDasharray="2.5 2.5"
                    opacity="0.85"
                  />
                  <path
                    d="M6.5 8.5a2 2 0 0 1 2-2h3.5a2.5 2.5 0 0 1 2.5 2.5v11.5a2 2 0 0 0-2-2H8.5a2 2 0 0 1-2-2v-8Z"
                    fill="currentColor"
                    opacity="0.95"
                  />
                  <path
                    d="M21.5 8.5a2 2 0 0 0-2-2H16a2.5 2.5 0 0 0-2.5 2.5v11.5a2 2 0 0 1 2-2h4a2 2 0 0 0 2-2v-8Z"
                    fill="#fde68a"
                    opacity="0.92"
                  />
                  <circle cx="14" cy="5" r="1.6" fill="#6ee7b7" />
                </svg>
              </span>
              <div>
                <p className="webapp-eyebrow">Scholarly Citation Instrument · CSL 1.0.2</p>
                <h1 id="webapp-main-title" tabIndex={-1} className="webapp-title">
                  Mendeley Citation Reconciler
                </h1>
                <p className="webapp-subtitle">
                  Standalone Browser Edition · Client-side .docx reconciliation with zero Word
                  installation or backend upload
                </p>
              </div>
            </div>

            <div className="webapp-chip-row">
              {session && (
                <span className="webapp-badge webapp-badge-info">
                  📄 {session.fileName}
                </span>
              )}
              <span className="webapp-badge webapp-badge-ok">● 100% Local Processing</span>
              <div className="webapp-theme-group" role="group" aria-label="Color theme">
                {(['system', 'light', 'dark'] as const).map((mode) => (
                  <button
                    key={mode}
                    type="button"
                    className="webapp-theme-btn"
                    aria-pressed={theme === mode}
                    onClick={() => setTheme(mode)}
                  >
                    {mode === 'system' ? 'Auto' : mode === 'light' ? 'Light' : 'Dark'}
                  </button>
                ))}
              </div>
            </div>
          </div>
        </div>
      </header>

      <nav className="webapp-nav" aria-label="Workflow steps">
        <div className="webapp-nav-inner">
          <div className="webapp-nav-list">
            <button
              type="button"
              className="webapp-tab"
              aria-current={tab === 'upload' ? 'page' : undefined}
              onClick={() => setTab('upload')}
            >
              <span>1. Upload Manuscript</span>
              {session && (
                <span className="webapp-tab-check" aria-hidden="true">
                  ✓
                </span>
              )}
            </button>
            <button
              type="button"
              className="webapp-tab"
              aria-current={tab === 'library' ? 'page' : undefined}
              onClick={() => setTab('library')}
            >
              <span>2. Library ({references.length})</span>
              {references.length > 0 && (
                <span className="webapp-tab-check" aria-hidden="true">
                  ✓
                </span>
              )}
            </button>
            <button
              type="button"
              className="webapp-tab"
              aria-current={tab === 'review' ? 'page' : undefined}
              onClick={() => setTab('review')}
            >
              <span>3. Review ({results.length})</span>
              {conversionPayload.approved.length > 0 && (
                <span className="webapp-tab-check" aria-hidden="true">
                  ✓
                </span>
              )}
            </button>
            <button
              type="button"
              className="webapp-tab"
              aria-current={tab === 'export' ? 'page' : undefined}
              onClick={() => setTab('export')}
            >
              <span>4. Convert &amp; Export</span>
              {lastConvertResult && (
                <span className="webapp-tab-check" aria-hidden="true">
                  ✓
                </span>
              )}
            </button>
          </div>
        </div>
      </nav>

      <main className="webapp-main">
        <div className="webapp-main-inner">
          {notice && notice.kind === 'error' && (
            <div className="webapp-banner webapp-banner-danger" role="alert">
              {notice.text}
            </div>
          )}
          <div
            className={
              notice && notice.kind !== 'error'
                ? `webapp-banner ${
                    notice.kind === 'success'
                      ? 'webapp-banner-ok'
                      : notice.kind === 'warn'
                        ? 'webapp-banner-warn'
                        : 'webapp-banner-info'
                  }`
                : 'visually-hidden'
            }
            role="status"
            aria-live="polite"
          >
            {notice && notice.kind !== 'error' ? notice.text : ''}
          </div>

          {tab === 'upload' && (
            <ManuscriptDropzone
              session={session}
              isLoading={isLoading}
              onSelectDocxFile={(file) => void handleSelectDocxFile(file)}
              onLoadDemo={() => void handleLoadDemo()}
              onDownloadOriginal={() => {
                if (session) {
                  downloadOriginalFile(session.originalBytes, session.fileName);
                }
              }}
              onContinueToLibrary={() => setTab('library')}
            />
          )}

          {tab === 'library' && (
            <WebLibraryPanel
              references={references}
              sourceLabel={sourceLabel}
              hasManuscript={Boolean(session)}
              onReplaceReferences={handleReplaceReferences}
              onAppendReferences={handleAppendReferences}
              onContinueToReview={() => setTab('review')}
              onNotify={notify}
            />
          )}

          {tab === 'review' && (
            <WebReviewWorkspace
              session={session}
              results={results}
              decisions={decisions}
              references={references}
              adapterMode={adapterMode}
              styleId={styleId}
              bibliographyOption={bibliographyOption}
              focusedParagraphIndex={focusedParagraphIndex}
              onAdapterModeChange={setAdapterMode}
              onStyleIdChange={setStyleId}
              onBibliographyOptionChange={setBibliographyOption}
              onFocusParagraph={handleFocusParagraph}
              onSelectCandidate={handleSelectCandidate}
              onSetAction={handleSetAction}
              onBatchApproveGroup={handleBatchApproveGroup}
              onBulkSetAction={handleBulkSetAction}
              onGoToExport={() => setTab('export')}
            />
          )}

          {tab === 'export' && (
            <WebExportAndStylePanel
              fileName={session?.fileName ?? 'manuscript.docx'}
              approvedCount={conversionPayload.approved.length}
              skippedCount={conversionPayload.skipped.length}
              activeStyleId={styleId}
              lastConvertResult={lastConvertResult}
              lastStyleResult={lastStyleResult}
              staleError={staleError}
              isBusy={isBusy}
              onConvert={() => void handleConvert()}
              onRescan={() => void handleRescan()}
              onSwitchStyle={(nextStyleId) => void handleSwitchStyle(nextStyleId)}
              onExport={onExport}
            />
          )}
        </div>
      </main>

      <footer className="webapp-footer">
        <div className="webapp-footer-inner">
          MCR v2.0 Standalone Web App · Runs 100% client-side in your browser · Original documents
          are never overwritten
        </div>
      </footer>
    </div>
  );
}

export default WebApp;
