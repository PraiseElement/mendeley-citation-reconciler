import { useId, useMemo, useState } from 'react';
import {
  getReferenceYear,
  listSupportedCslStyles,
  type AmbiguityReason,
  type BibliographyHandlingOption,
  type CanonicalReference,
  type CitationAdapterMode,
  type ManuscriptExtractionResult,
  type OccurrenceReconciliationResult,
  type ReconciliationStatus,
} from '@mcr/core';
import {
  AlertTriangleIcon,
  CheckCircleIcon,
  CheckIcon,
  ChevronDownIcon,
  LocateIcon,
  RepeatIcon,
  SearchIcon,
  SlidersIcon,
  XCircleIcon,
} from '@mcr/ui';
import {
  countByStatus,
  isOccurrenceFullyResolved,
  type DecisionMap,
} from '../state/reconciliationState.js';

export interface ReviewWorkspaceProps {
  extraction: ManuscriptExtractionResult | null;
  results: OccurrenceReconciliationResult[];
  decisions: DecisionMap;
  references: CanonicalReference[];
  adapterMode: CitationAdapterMode | 'auto';
  styleId: string;
  bibliographyOption: BibliographyHandlingOption;
  isScanning: boolean;
  onAdapterModeChange: (mode: CitationAdapterMode | 'auto') => void;
  onStyleIdChange: (styleId: string) => void;
  onBibliographyOptionChange: (opt: BibliographyHandlingOption) => void;
  onScanDocument: () => void;
  onLocateInWord: (rawText: string, paragraphIndex: number) => void;
  onSelectCandidate: (occurrenceId: string, itemIndex: number, ref: CanonicalReference) => void;
  onSetAction: (occurrenceId: string, action: 'approve' | 'skip') => void;
  onBatchApproveGroup: (occurrenceId: string) => void;
  onGoToConvert: () => void;
}

const REASON_LABELS: Record<AmbiguityReason, string> = {
  'doi-conflict': 'DOI conflict',
  'year-mismatch': 'Year mismatch',
  'margin-below-15': 'Margin < 15 pts',
  'multiple-collection-candidates-same-author-year': 'Duplicate author-year in library',
  'manuscript-bibliography-collision': 'Bibliography collision',
  'below-auto-approve-threshold': 'Below threshold',
  'no-viable-candidate': 'No viable match',
};

function renderStatusBadge(status: ReconciliationStatus) {
  if (status === 'AUTO_APPROVED') {
    return (
      <span className="mcr-badge mcr-badge-success">
        <CheckCircleIcon size={11} />
        <span>Auto-approved</span>
      </span>
    );
  }
  if (status === 'AMBIGUOUS') {
    return (
      <span className="mcr-badge mcr-badge-warn">
        <AlertTriangleIcon size={11} />
        <span>Ambiguous</span>
      </span>
    );
  }
  return (
    <span className="mcr-badge mcr-badge-danger">
      <XCircleIcon size={11} />
      <span>Unmatched</span>
    </span>
  );
}

function refOptionLabel(ref: CanonicalReference): string {
  const firstAuthor = ref.csl.author?.[0];
  const surname = firstAuthor?.family ?? firstAuthor?.literal ?? 'Unknown';
  const year = getReferenceYear(ref.csl) ?? 'n.d.';
  const title = (ref.csl.title ?? 'Untitled').slice(0, 56);
  const tag = ref.mendeley_uuid ? 'UUID' : ref.source_kind;
  return `${surname} (${year}) — ${title} [${tag}]`;
}

function renderHighlightedSnippet(snippet: string, target: string) {
  if (!target) return snippet;
  const idx = snippet.indexOf(target);
  if (idx === -1) return snippet;
  return (
    <>
      {snippet.slice(0, idx)}
      <mark className="mcr-cite-mark">{target}</mark>
      {snippet.slice(idx + target.length)}
    </>
  );
}

export function ReviewWorkspace({
  extraction,
  results,
  decisions,
  references,
  adapterMode,
  styleId,
  bibliographyOption,
  isScanning,
  onAdapterModeChange,
  onStyleIdChange,
  onBibliographyOptionChange,
  onScanDocument,
  onLocateInWord,
  onSelectCandidate,
  onSetAction,
  onBatchApproveGroup,
  onGoToConvert,
}: ReviewWorkspaceProps) {
  const uid = useId();
  const styles = useMemo(() => listSupportedCslStyles(), []);
  const [statusFilter, setStatusFilter] = useState<'ALL' | ReconciliationStatus>('ALL');
  const [query, setQuery] = useState('');

  const metrics = useMemo(() => countByStatus(results), [results]);

  const groupCounts = useMemo(() => {
    const map = new Map<string, number>();
    for (const res of results) {
      const k = res.occurrence.dedupGroupKey;
      map.set(k, (map.get(k) ?? 0) + 1);
    }
    return map;
  }, [results]);

  const filteredResults = useMemo(() => {
    const q = query.trim().toLowerCase();
    return results.filter((res) => {
      if (statusFilter !== 'ALL' && res.overallStatus !== statusFilter) {
        return false;
      }
      if (!q) return true;
      const hay = `${res.occurrence.rawText} ${res.occurrence.contextSnippet}`.toLowerCase();
      return hay.includes(q);
    });
  }, [results, statusFilter, query]);

  const approvedCount = useMemo(
    () =>
      results.filter((res) =>
        isOccurrenceFullyResolved(res, decisions[res.occurrence.occurrenceId]),
      ).length,
    [results, decisions],
  );

  const unresolvedCount = useMemo(
    () =>
      results.filter(
        (res) =>
          res.overallStatus !== 'AUTO_APPROVED' &&
          !isOccurrenceFullyResolved(res, decisions[res.occurrence.occurrenceId]),
      ).length,
    [results, decisions],
  );

  const totalSafe = Math.max(metrics.total, 1);
  const pctApproved = Math.round((approvedCount / totalSafe) * 100);
  const pctPending = Math.round((unresolvedCount / totalSafe) * 100);
  const pctRest = Math.max(0, 100 - pctApproved - pctPending);

  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: '0.68rem' }}>
      <section className="mcr-card" aria-labelledby={`${uid}-scan-heading`}>
        <div className="mcr-header-row">
          <h2 id={`${uid}-scan-heading`} className="mcr-section-title">
            Manuscript Scan
          </h2>
          {extraction && (
            <span className="mcr-badge mcr-badge-info">
              {approvedCount}/{metrics.total} Ready ({metrics.total > 0 ? pctApproved : 0}%)
            </span>
          )}
        </div>

        <div className="mcr-btn-row">
          <button
            type="button"
            className="mcr-btn mcr-btn-primary"
            disabled={isScanning || references.length === 0}
            onClick={onScanDocument}
          >
            {isScanning ? 'Scanning…' : 'Scan Document'}
          </button>
          <button
            type="button"
            className="mcr-btn"
            disabled={approvedCount === 0}
            onClick={onGoToConvert}
          >
            Proceed to Convert ({approvedCount} Approved)
          </button>
        </div>

        {references.length === 0 && (
          <p className="mcr-muted">
            Import a RIS/BibTeX file or connect Mendeley in the Library tab first.
          </p>
        )}

        <details className="mcr-ui-disclosure">
          <summary>
            <span style={{ display: 'inline-flex', alignItems: 'center', gap: '0.32rem' }}>
              <SlidersIcon size={12} />
              <span>Insertion &amp; Bibliography Options</span>
            </span>
            <ChevronDownIcon size={13} className="mcr-ui-disclosure-chevron" />
          </summary>
          <div className="mcr-ui-disclosure-body">
            <div className="mcr-field">
              <label htmlFor={`${uid}-adapter-mode`}>Citation Output Mode</label>
              <select
                id={`${uid}-adapter-mode`}
                className="mcr-select"
                value={adapterMode}
                onChange={(e) =>
                  onAdapterModeChange(e.target.value as CitationAdapterMode | 'auto')
                }
              >
                <option value="auto">Auto (Native Mendeley Cite v3 if UUIDs present)</option>
                <option value="mendeley-cite">Mode 1: Native Mendeley Cite v3</option>
                <option value="csl-standalone">Mode 2: MCR-managed (Standalone CSL)</option>
              </select>
            </div>
            <div className="mcr-grid-two">
              <div className="mcr-field">
                <label htmlFor={`${uid}-style`}>Target Citation Style</label>
                <select
                  id={`${uid}-style`}
                  className="mcr-select"
                  value={styleId}
                  onChange={(e) => onStyleIdChange(e.target.value)}
                >
                  {styles.map((s) => (
                    <option key={s.key} value={s.key}>
                      {s.descriptor.title}
                    </option>
                  ))}
                </select>
              </div>
              <div className="mcr-field">
                <label htmlFor={`${uid}-bib`}>Bibliography Handling</label>
                <select
                  id={`${uid}-bib`}
                  className="mcr-select"
                  value={bibliographyOption}
                  onChange={(e) =>
                    onBibliographyOptionChange(e.target.value as BibliographyHandlingOption)
                  }
                >
                  <option value="replace-plain-text">Replace plain-text References</option>
                  <option value="append-if-missing">Append if missing</option>
                  <option value="preserve-plain-text">Preserve plain-text</option>
                  <option value="none">Do not modify bibliography</option>
                </select>
              </div>
            </div>
          </div>
        </details>

        {extraction && (
          <>
            <div className="mcr-metrics">
              <div className="mcr-metric">
                <span className="mcr-metric-value">{metrics.total}</span>
                <span className="mcr-metric-label">Detected</span>
              </div>
              <div className="mcr-metric">
                <span className="mcr-metric-value">{metrics.autoApproved}</span>
                <span className="mcr-metric-label">
                  <CheckCircleIcon size={11} style={{ color: 'var(--mcr-ok-accent)' }} />
                  <span>Auto</span>
                </span>
              </div>
              <div className="mcr-metric">
                <span className="mcr-metric-value">{metrics.ambiguous}</span>
                <span className="mcr-metric-label">
                  <AlertTriangleIcon size={11} style={{ color: 'var(--mcr-warn-accent)' }} />
                  <span>Ambiguous</span>
                </span>
              </div>
              <div className="mcr-metric">
                <span className="mcr-metric-value">{metrics.unmatched}</span>
                <span className="mcr-metric-label">
                  <XCircleIcon size={11} style={{ color: 'var(--mcr-danger-accent)' }} />
                  <span>Unmatched</span>
                </span>
              </div>
            </div>

            {metrics.total > 0 && (
              <div
                className="mcr-progress-track"
                role="progressbar"
                aria-label="Citation readiness"
                aria-valuemin={0}
                aria-valuemax={metrics.total}
                aria-valuenow={approvedCount}
              >
                <div className="mcr-progress-seg-ok" style={{ width: `${pctApproved}%` }} />
                <div className="mcr-progress-seg-warn" style={{ width: `${pctPending}%` }} />
                <div className="mcr-progress-seg-danger" style={{ width: `${pctRest}%` }} />
              </div>
            )}

            <p className="mcr-muted">
              Mined {extraction.minedBibliography.length} bibliography entries · Protected{' '}
              {extraction.existingSmartCitationCount} smart fields · SHA-256{' '}
              <code className="mcr-ui-code">{extraction.sha256.slice(0, 10)}…</code>
            </p>
          </>
        )}
      </section>

      {results.length > 0 && (
        <section className="mcr-card" aria-labelledby={`${uid}-filter-heading`}>
          <h2 id={`${uid}-filter-heading`} className="mcr-section-title">
            Citation Review Queue ({filteredResults.length}/{results.length})
          </h2>

          <div className="mcr-chip-row">
            {(
              [
                ['ALL', `All (${metrics.total})`],
                ['AMBIGUOUS', `Needs Review (${metrics.ambiguous})`],
                ['UNMATCHED', `Unmatched (${metrics.unmatched})`],
                ['AUTO_APPROVED', `Auto (${metrics.autoApproved})`],
              ] as const
            ).map(([val, label]) => (
              <button
                key={val}
                type="button"
                className={`mcr-btn mcr-btn-sm${statusFilter === val ? ' mcr-btn-primary' : ''}`}
                aria-pressed={statusFilter === val}
                onClick={() => setStatusFilter(val)}
              >
                {label}
              </button>
            ))}
          </div>

          <div role="search" aria-label="Filter detected citations">
            <div className="mcr-field">
              <label htmlFor={`${uid}-occ-search`} className="visually-hidden">
                Search citations
              </label>
              <div className="mcr-search-wrap">
                <SearchIcon size={13} className="mcr-search-icon" />
                <input
                  id={`${uid}-occ-search`}
                  className="mcr-input mcr-input-search"
                  type="search"
                  value={query}
                  onChange={(e) => setQuery(e.target.value)}
                  placeholder="Filter by author, year, or context…"
                />
              </div>
            </div>
          </div>

          {filteredResults.length === 0 ? (
            <div className="mcr-empty-state">No citations match the selected filter.</div>
          ) : (
            <ul className="mcr-list">
              {filteredResults.map((res) => {
                const occ = res.occurrence;
                const decision = decisions[occ.occurrenceId];
                const repeatCount = groupCounts.get(occ.dedupGroupKey) ?? 1;
                const resolved = isOccurrenceFullyResolved(res, decision);
                const cardAccent = resolved
                  ? 'approved'
                  : res.overallStatus === 'AMBIGUOUS'
                    ? 'ambiguous'
                    : 'unmatched';

                return (
                  <li key={occ.occurrenceId}>
                    <article
                      className="mcr-card mcr-cite-card"
                      data-status={cardAccent}
                      aria-label={`Citation ${occ.rawText}`}
                    >
                      <div className="mcr-occ-header">
                        <h3 className="mcr-card-title mcr-occ-raw">{occ.rawText}</h3>
                        <div className="mcr-chip-row">
                          {renderStatusBadge(res.overallStatus)}
                          <span
                            className={`mcr-badge ${
                              resolved ? 'mcr-badge-success' : 'mcr-badge-info'
                            }`}
                          >
                            {resolved ? (
                              <>
                                <CheckIcon size={10} />
                                <span>Approved</span>
                              </>
                            ) : (
                              <span>Skipped</span>
                            )}
                          </span>
                        </div>
                      </div>

                      <p className="mcr-snippet">
                        {renderHighlightedSnippet(occ.contextSnippet, occ.rawText)}
                      </p>

                      <div className="mcr-chip-row">
                        <span className="mcr-badge mcr-badge-info">
                          P{occ.paragraphIndex + 1} · {occ.mode}
                        </span>
                        {occ.items.some((i) => Boolean(i.enrichment)) && (
                          <span className="mcr-badge mcr-badge-success">
                            <CheckIcon size={10} />
                            <span>Enriched</span>
                          </span>
                        )}
                        {repeatCount > 1 && (
                          <span className="mcr-badge mcr-badge-warn">
                            <RepeatIcon size={10} />
                            <span>Appears {repeatCount}× in manuscript</span>
                          </span>
                        )}
                      </div>

                      {res.itemResults.map((itemRes) => {
                        const selectedRef = decision?.selectedRefByItemIndex[itemRes.itemIndex];
                        const selectedKey = selectedRef?.source_record_key ?? '';
                        const topScore = itemRes.topCandidate?.score;
                        const scoreBreakdown = itemRes.topCandidate?.featureBreakdown ?? [];

                        return (
                          <div
                            key={`${occ.occurrenceId}-${itemRes.itemIndex}`}
                            className="mcr-item-box"
                          >
                            <div className="mcr-occ-header">
                              <strong style={{ fontSize: '0.78rem' }}>
                                {itemRes.extractedItem.firstAuthorSurname} (
                                {itemRes.extractedItem.year}
                                {itemRes.extractedItem.yearSuffix})
                              </strong>
                              <span className="mcr-muted">
                                {itemRes.profile === 'profile-a-enriched'
                                  ? 'Enriched'
                                  : 'Author-Year'}
                                {topScore !== undefined ? ` · ${topScore}/100` : ''}
                                {itemRes.marginOverSecond !== null
                                  ? ` (+${itemRes.marginOverSecond})`
                                  : ''}
                              </span>
                            </div>

                            {itemRes.reasons.length > 0 && (
                              <div className="mcr-chip-row">
                                {itemRes.reasons.map((reason) => (
                                  <span key={reason} className="mcr-badge mcr-badge-warn">
                                    <AlertTriangleIcon size={10} />
                                    <span>{REASON_LABELS[reason]}</span>
                                  </span>
                                ))}
                              </div>
                            )}

                            <div className="mcr-field">
                              <label
                                htmlFor={`${uid}-pick-${occ.occurrenceId}-${itemRes.itemIndex}`}
                              >
                                Matched reference
                              </label>
                              <select
                                id={`${uid}-pick-${occ.occurrenceId}-${itemRes.itemIndex}`}
                                className="mcr-select"
                                value={selectedKey}
                                onChange={(e) => {
                                  const chosen =
                                    itemRes.candidates.find(
                                      (c) => c.reference.source_record_key === e.target.value,
                                    )?.reference ??
                                    references.find((r) => r.source_record_key === e.target.value);
                                  if (chosen) {
                                    onSelectCandidate(occ.occurrenceId, itemRes.itemIndex, chosen);
                                  }
                                }}
                              >
                                <option value="">-- Choose a reference --</option>
                                {itemRes.candidates.length > 0 && (
                                  <optgroup label="Ranked Candidates">
                                    {itemRes.candidates.map((cand) => (
                                      <option
                                        key={cand.reference.source_record_key}
                                        value={cand.reference.source_record_key}
                                      >
                                        [{cand.score}] {refOptionLabel(cand.reference)}
                                      </option>
                                    ))}
                                  </optgroup>
                                )}
                                <optgroup label="Full Library (Manual Override)">
                                  {references
                                    .filter(
                                      (r) =>
                                        !itemRes.candidates.some(
                                          (c) =>
                                            c.reference.source_record_key === r.source_record_key,
                                        ),
                                    )
                                    .map((ref) => (
                                      <option
                                        key={ref.source_record_key}
                                        value={ref.source_record_key}
                                      >
                                        {refOptionLabel(ref)}
                                      </option>
                                    ))}
                                </optgroup>
                              </select>
                            </div>

                            {scoreBreakdown.length > 0 && (
                              <details className="mcr-ui-disclosure">
                                <summary style={{ padding: '0.32rem 0.5rem', fontSize: '0.72rem' }}>
                                  <span>Score breakdown</span>
                                  <ChevronDownIcon size={12} className="mcr-ui-disclosure-chevron" />
                                </summary>
                                <div className="mcr-ui-disclosure-body" style={{ padding: 0 }}>
                                  <div
                                    className="mcr-table-wrap"
                                    style={{ border: 0, borderRadius: 0 }}
                                  >
                                    <table className="mcr-table">
                                      <thead>
                                        <tr>
                                          <th>Feature</th>
                                          <th>Wt.</th>
                                          <th>Sim.</th>
                                          <th>Pts</th>
                                        </tr>
                                      </thead>
                                      <tbody>
                                        {scoreBreakdown.map((f) => (
                                          <tr key={f.feature}>
                                            <td>{f.feature}</td>
                                            <td>{Math.round(f.renormalizedWeight * 100)}%</td>
                                            <td>{Math.round(f.rawSimilarity * 100)}%</td>
                                            <td>{f.weightedPoints.toFixed(1)}</td>
                                          </tr>
                                        ))}
                                      </tbody>
                                    </table>
                                  </div>
                                </div>
                              </details>
                            )}
                          </div>
                        );
                      })}

                      <div className="mcr-btn-row">
                        <button
                          type="button"
                          className="mcr-btn mcr-btn-sm mcr-btn-primary"
                          disabled={
                            !res.itemResults.every((i) =>
                              Boolean(decision?.selectedRefByItemIndex[i.itemIndex]),
                            )
                          }
                          onClick={() => onSetAction(occ.occurrenceId, 'approve')}
                        >
                          Approve
                        </button>
                        <button
                          type="button"
                          className="mcr-btn mcr-btn-sm"
                          onClick={() => onSetAction(occ.occurrenceId, 'skip')}
                        >
                          Skip
                        </button>
                        <button
                          type="button"
                          className="mcr-btn mcr-btn-sm"
                          onClick={() => onLocateInWord(occ.rawText, occ.paragraphIndex)}
                        >
                          <LocateIcon size={12} />
                          <span>Locate in Word</span>
                        </button>
                        {repeatCount > 1 && (
                          <button
                            type="button"
                            className="mcr-btn mcr-btn-sm"
                            disabled={
                              !res.itemResults.every((i) =>
                                Boolean(decision?.selectedRefByItemIndex[i.itemIndex]),
                              )
                            }
                            onClick={() => onBatchApproveGroup(occ.occurrenceId)}
                          >
                            Apply to all {repeatCount} identical
                          </button>
                        )}
                      </div>
                    </article>
                  </li>
                );
              })}
            </ul>
          )}
        </section>
      )}
    </div>
  );
}
