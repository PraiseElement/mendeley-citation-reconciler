import { useEffect, useMemo, useRef, useState } from 'react';
import {
  extractCitationsFromDocx,
  loadDocxManuscript,
  reconcileCitations,
  StaleDocumentChecksumError,
  type ApplyReconciledCitationsResult,
  type BibliographyHandlingOption,
  type CanonicalReference,
  type CitationAdapterMode,
  type ManuscriptExtractionResult,
  type OccurrenceReconciliationResult,
  type SwitchStyleResult,
} from '@mcr/core';
import { ConvertAndStylePanel } from './components/ConvertAndStylePanel.js';
import { LibraryPanel } from './components/LibraryPanel.js';
import { ReviewWorkspace } from './components/ReviewWorkspace.js';
import {
  InMemoryPreviewWordBridge,
  OfficeJsWordBridge,
  type WordHostAdapter,
} from './office/wordBridge.js';
import {
  batchApproveByDedupGroup,
  buildConversionPayload,
  buildInitialDecisionMap,
  selectCandidateForItem,
  setOccurrenceAction,
  type DecisionMap,
} from './state/reconciliationState.js';

export type TaskPaneTab = 'library' | 'review' | 'convert';
export type AddinTheme = 'system' | 'light' | 'dark';

export interface WordAddinAppProps {
  bridge?: WordHostAdapter;
  initialReferences?: CanonicalReference[];
  initialTab?: TaskPaneTab;
}

interface Notice {
  text: string;
  kind: 'info' | 'success' | 'warn' | 'error';
}

export function WordAddinApp({
  bridge: providedBridge,
  initialReferences = [],
  initialTab = 'library',
}: WordAddinAppProps) {
  const defaultPreviewRef = useRef<InMemoryPreviewWordBridge | null>(null);
  const [activeBridge, setActiveBridge] = useState<WordHostAdapter>(() => {
    if (providedBridge) return providedBridge;
    const preview = new InMemoryPreviewWordBridge();
    defaultPreviewRef.current = preview;
    return preview;
  });

  const [tab, setTab] = useState<TaskPaneTab>(initialTab);
  const [theme, setTheme] = useState<AddinTheme>('system');
  const [references, setReferences] = useState<CanonicalReference[]>(initialReferences);
  const [librarySourceLabel, setLibrarySourceLabel] = useState<string>(
    initialReferences.length > 0 ? 'Preloaded library' : 'None loaded',
  );

  const [adapterMode, setAdapterMode] = useState<CitationAdapterMode | 'auto'>('auto');
  const [styleId, setStyleId] = useState<string>('apa');
  const [bibliographyOption, setBibliographyOption] =
    useState<BibliographyHandlingOption>('replace-plain-text');

  const [extraction, setExtraction] = useState<ManuscriptExtractionResult | null>(null);
  const [results, setResults] = useState<OccurrenceReconciliationResult[]>([]);
  const [decisions, setDecisions] = useState<DecisionMap>({});

  const [lastConvertResult, setLastConvertResult] =
    useState<ApplyReconciledCitationsResult | null>(null);
  const [lastStyleResult, setLastStyleResult] = useState<SwitchStyleResult | null>(null);
  const [staleError, setStaleError] = useState<string | null>(null);

  const [isScanning, setIsScanning] = useState(false);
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

  useEffect(() => {
    if (providedBridge) {
      setActiveBridge(providedBridge);
      return;
    }
    let cancelled = false;
    const officeBridge = new OfficeJsWordBridge();
    void officeBridge.detectWordHost().then((isWord) => {
      if (!cancelled && isWord) {
        setActiveBridge(officeBridge);
        setNotice({
          text: 'Connected to Microsoft Word via Office.js.',
          kind: 'success',
        });
      }
    });
    return () => {
      cancelled = true;
    };
  }, [providedBridge]);

  const notify = (text: string, kind: Notice['kind']) => {
    setNotice({ text, kind });
  };

  const conversionPayload = useMemo(
    () => buildConversionPayload(results, decisions),
    [results, decisions],
  );

  const handleReplaceReferences = (refs: CanonicalReference[], sourceLabel: string) => {
    setReferences(refs);
    setLibrarySourceLabel(sourceLabel);
    if (extraction) {
      const reconciled = reconcileCitations(extraction.occurrences, refs);
      setResults(reconciled);
      setDecisions(buildInitialDecisionMap(reconciled));
    }
  };

  const handleAppendReferences = (refs: CanonicalReference[], sourceLabel: string) => {
    const existingKeys = new Set(references.map((r) => r.source_record_key));
    const merged = [...references];
    for (const ref of refs) {
      if (!existingKeys.has(ref.source_record_key)) {
        merged.push(ref);
      }
    }
    setReferences(merged);
    setLibrarySourceLabel(`${librarySourceLabel} + ${sourceLabel}`);
    if (extraction) {
      const reconciled = reconcileCitations(extraction.occurrences, merged);
      setResults(reconciled);
      setDecisions(buildInitialDecisionMap(reconciled));
    }
  };

  const handleScanDocument = async () => {
    if (references.length === 0) {
      notify('Load a reference library before scanning the document.', 'warn');
      setTab('library');
      return;
    }
    setIsScanning(true);
    setStaleError(null);
    try {
      const bytes = await activeBridge.readActiveDocumentBytes();
      const manuscript = await loadDocxManuscript(bytes);
      const extracted = extractCitationsFromDocx(manuscript);
      const reconciled = reconcileCitations(extracted.occurrences, references);

      setExtraction(extracted);
      setResults(reconciled);
      setDecisions(buildInitialDecisionMap(reconciled));
      setLastConvertResult(null);
      setLastStyleResult(null);
      setTab('review');
      notify(
        `Scanned ${extracted.totalParagraphs} paragraphs: found ${extracted.occurrences.length} plain-text citations (${reconciled.filter((r) => r.overallStatus === 'AMBIGUOUS').length} ambiguous).`,
        'success',
      );
    } catch (err) {
      notify(err instanceof Error ? err.message : 'Failed to scan document.', 'error');
    } finally {
      setIsScanning(false);
    }
  };

  const handleLocateInWord = async (rawText: string, paragraphIndex: number) => {
    try {
      const res = await activeBridge.locateCitationInWord(rawText, paragraphIndex);
      notify(res.message, res.found ? 'info' : 'warn');
    } catch (err) {
      notify(err instanceof Error ? err.message : 'Could not locate citation in Word.', 'error');
    }
  };

  const handleSelectCandidate = (
    occurrenceId: string,
    itemIndex: number,
    ref: CanonicalReference,
  ) => {
    setDecisions((prev) => selectCandidateForItem(prev, occurrenceId, itemIndex, ref));
  };

  const handleSetAction = (occurrenceId: string, action: 'approve' | 'skip') => {
    setDecisions((prev) => setOccurrenceAction(prev, occurrenceId, action));
  };

  const handleBatchApproveGroup = (occurrenceId: string) => {
    const outcome = batchApproveByDedupGroup(results, decisions, occurrenceId);
    setDecisions(outcome.decisions);
    notify(
      `Applied selected match to ${outcome.affectedOccurrenceIds.length} identical occurrences (paragraphs ${outcome.affectedParagraphNumbers.join(', ')}).`,
      'success',
    );
  };

  const handleConvert = async () => {
    if (!extraction) {
      notify('Scan the document first.', 'warn');
      return;
    }
    if (conversionPayload.approved.length === 0) {
      notify('Approve at least one citation before converting.', 'warn');
      return;
    }
    setIsBusy(true);
    setStaleError(null);
    try {
      const res = await activeBridge.convertCitations({
        expectedSourceSha256: extraction.sha256,
        decisions: conversionPayload.approved,
        skippedOccurrences: conversionPayload.skipped,
        styleId,
        locale: 'en-US',
        adapterMode,
        bibliographyOption,
      });
      setLastConvertResult(res);
      setLastStyleResult(null);
      notify(
        `Converted ${res.auditReport.totalConverted} citations (${res.managedLabel}). Preservation ${res.preservation.passed ? 'passed' : 'reported issues'}.`,
        res.preservation.passed ? 'success' : 'warn',
      );
    } catch (err) {
      if (err instanceof StaleDocumentChecksumError) {
        setStaleError(err.message);
        notify('Document changed since last scan. Please rescan before converting.', 'error');
      } else {
        notify(err instanceof Error ? err.message : 'Conversion failed.', 'error');
      }
    } finally {
      setIsBusy(false);
    }
  };

  const handleSwitchStyle = async (targetStyleId: string) => {
    setIsBusy(true);
    try {
      const res = await activeBridge.switchCitationStyle(targetStyleId, 'en-US');
      setStyleId(targetStyleId);
      setLastStyleResult(res);
      notify(
        `Switched citation style to ${targetStyleId} (${res.updatedCitationCount} citations updated).`,
        'success',
      );
    } catch (err) {
      notify(err instanceof Error ? err.message : 'Style switch failed.', 'error');
    } finally {
      setIsBusy(false);
    }
  };

  const handleLoadPreviewDocx = async (event: React.ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0];
    if (!file || !activeBridge.loadPreviewDocument) return;
    try {
      const buffer = await file.arrayBuffer();
      activeBridge.loadPreviewDocument(new Uint8Array(buffer), file.name);
      setExtraction(null);
      setResults([]);
      setDecisions({});
      setLastConvertResult(null);
      setLastStyleResult(null);
      notify(`Loaded preview manuscript "${file.name}". Ready to scan.`, 'success');
    } catch (err) {
      notify(err instanceof Error ? err.message : 'Failed to load .docx preview file.', 'error');
    } finally {
      event.target.value = '';
    }
  };

  return (
    <div className="mcr-shell">
      <header className="mcr-header">
        <div className="mcr-header-row">
          <div className="mcr-brand-lockup">
            <span className="mcr-brand-mark" aria-hidden="true">
              <svg width="18" height="18" viewBox="0 0 28 28" fill="none">
                <circle
                  cx="14"
                  cy="14"
                  r="11"
                  stroke="#e6b05c"
                  strokeWidth="1.3"
                  strokeDasharray="2.5 2.5"
                  opacity="0.88"
                />
                <path
                  d="M6.5 8.5a2 2 0 0 1 2-2h3.5a2.5 2.5 0 0 1 2.5 2.5v11.5a2 2 0 0 0-2-2H8.5a2 2 0 0 1-2-2v-8Z"
                  fill="currentColor"
                />
                <path
                  d="M21.5 8.5a2 2 0 0 0-2-2H16a2.5 2.5 0 0 0-2.5 2.5v11.5a2 2 0 0 1 2-2h4a2 2 0 0 0 2-2v-8Z"
                  fill="#fde68a"
                />
                <circle cx="14" cy="5" r="1.6" fill="#6ee7b7" />
              </svg>
            </span>
            <div>
              <p className="mcr-eyebrow">Scholarly Word Instrument · CSL 1.0.2</p>
              <h1 className="mcr-title">Mendeley Citation Reconciler</h1>
              <p className="mcr-subtitle">{activeBridge.hostLabel}</p>
            </div>
          </div>

          <div className="mcr-chip-row">
            <span
              className={`mcr-badge ${
                activeBridge.hostMode === 'word' ? 'mcr-badge-success' : 'mcr-badge-info'
              }`}
            >
              {activeBridge.hostMode === 'word' ? '● Word Live' : '◐ Preview Mode'}
            </span>
            <div className="mcr-theme-group" role="group" aria-label="Task pane theme">
              {(['system', 'light', 'dark'] as const).map((mode) => (
                <button
                  key={mode}
                  type="button"
                  className="mcr-theme-btn"
                  aria-pressed={theme === mode}
                  onClick={() => setTheme(mode)}
                >
                  {mode === 'system' ? 'Auto' : mode === 'light' ? 'Light' : 'Dark'}
                </button>
              ))}
            </div>
          </div>
        </div>
        {activeBridge.hostMode === 'preview' && activeBridge.loadPreviewDocument && (
          <div className="mcr-field" style={{ marginTop: '0.5rem' }}>
            <label htmlFor="mcr-preview-docx-input">
              Preview .docx ({activeBridge.getDocumentName()})
            </label>
            <input
              id="mcr-preview-docx-input"
              className="mcr-input"
              type="file"
              accept=".docx"
              onChange={(e) => void handleLoadPreviewDocx(e)}
            />
          </div>
        )}
      </header>

      <nav className="mcr-nav" aria-label="Task pane sections">
        <button
          type="button"
          className="mcr-tab"
          aria-current={tab === 'library' ? 'page' : undefined}
          onClick={() => setTab('library')}
        >
          1. Library ({references.length})
        </button>
        <button
          type="button"
          className="mcr-tab"
          aria-current={tab === 'review' ? 'page' : undefined}
          onClick={() => setTab('review')}
        >
          2. Scan &amp; Review ({results.length})
        </button>
        <button
          type="button"
          className="mcr-tab"
          aria-current={tab === 'convert' ? 'page' : undefined}
          onClick={() => setTab('convert')}
        >
          3. Convert &amp; Style
        </button>
      </nav>

      <main className="mcr-main">
        {notice && notice.kind === 'error' && (
          <div className="mcr-banner mcr-banner-danger" role="alert">
            {notice.text}
          </div>
        )}
        <div
          className={
            notice && notice.kind !== 'error'
              ? `mcr-banner ${
                  notice.kind === 'success'
                    ? 'mcr-banner-success'
                    : notice.kind === 'warn'
                      ? 'mcr-banner-warn'
                      : 'mcr-banner-info'
                }`
              : 'visually-hidden'
          }
          role="status"
          aria-live="polite"
        >
          {notice && notice.kind !== 'error' ? notice.text : ''}
        </div>

        {tab === 'library' && (
          <LibraryPanel
            references={references}
            librarySourceLabel={librarySourceLabel}
            onReplaceReferences={handleReplaceReferences}
            onAppendReferences={handleAppendReferences}
            onNotify={notify}
          />
        )}

        {tab === 'review' && (
          <ReviewWorkspace
            extraction={extraction}
            results={results}
            decisions={decisions}
            references={references}
            adapterMode={adapterMode}
            styleId={styleId}
            bibliographyOption={bibliographyOption}
            isScanning={isScanning}
            onAdapterModeChange={setAdapterMode}
            onStyleIdChange={setStyleId}
            onBibliographyOptionChange={setBibliographyOption}
            onScanDocument={() => void handleScanDocument()}
            onLocateInWord={(rawText, paragraphIndex) =>
              void handleLocateInWord(rawText, paragraphIndex)
            }
            onSelectCandidate={handleSelectCandidate}
            onSetAction={handleSetAction}
            onBatchApproveGroup={handleBatchApproveGroup}
            onGoToConvert={() => setTab('convert')}
          />
        )}

        {tab === 'convert' && (
          <ConvertAndStylePanel
            approvedCount={conversionPayload.approved.length}
            skippedCount={conversionPayload.skipped.length}
            activeStyleId={styleId}
            lastConvertResult={lastConvertResult}
            lastStyleResult={lastStyleResult}
            staleError={staleError}
            isBusy={isBusy}
            documentName={activeBridge.getDocumentName()}
            onConvert={() => void handleConvert()}
            onRescan={() => void handleScanDocument()}
            onSwitchStyle={(nextStyle) => void handleSwitchStyle(nextStyle)}
          />
        )}
      </main>

      <footer className="mcr-footer">
        MCR v2.0 · 100% client-side manuscript processing · Zero backend manuscript upload
      </footer>
    </div>
  );
}

export default WordAddinApp;
