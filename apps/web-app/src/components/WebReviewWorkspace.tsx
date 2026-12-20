import { useId, useMemo, useState } from 'react';
import {
  getReferenceYear,
  listSupportedCslStyles,
  type AmbiguityReason,
  type BibliographyHandlingOption,
  type CanonicalReference,
  type CitationAdapterMode,
  type OccurrenceReconciliationResult,
  type ReconciliationStatus,
} from '@mcr/core';
import {
  AlertTriangleIcon,
  CheckCircleIcon,
  CheckIcon,
  ChevronDownIcon,
  ExternalLinkIcon,
  RepeatIcon,
  SearchIcon,
  StatusDotIcon,
  XCircleIcon,
} from '@mcr/ui';
import type { WebManuscriptSession } from '../state/manuscriptSession.js';
import {
  isWebOccurrenceResolved,
  summarizeWebCounts,
  type WebDecisionMap,
} from '../state/reviewDecisions.js';

export interface WebReviewWorkspaceProps {
  session: WebManuscriptSession | null;
  results: OccurrenceReconciliationResult[];
  decisions: WebDecisionMap;
  references: CanonicalReference[];
  adapterMode: CitationAdapterMode | 'auto';
  styleId: string;
  bibliographyOption: BibliographyHandlingOption;
  focusedParagraphIndex: number | null;
  onAdapterModeChange: (mode: CitationAdapterMode | 'auto') => void;
  onStyleIdChange: (styleId: string) => void;
  onBibliographyOptionChange: (opt: BibliographyHandlingOption) => void;
  onFocusParagraph: (paragraphIndex: number) => void;
  onSelectCandidate: (occurrenceId: string, itemIndex: number, ref: CanonicalReference) => void;
  onSetAction: (occurrenceId: string, action: 'approve' | 'skip') => void;
  onBatchApproveGroup: (occurrenceId: string) => void;
  onBulkSetAction?: (mode: 'approve-all-matched' | 'reset-auto-only') => void;
  onGoToExport: () => void;
}

const REASON_LABELS: Record<AmbiguityReason, string> = {
  'doi-conflict': 'DOI conflict',
  'year-mismatch': 'Year mismatch',
  'margin-below-15': 'Margin < 15 pts',
  'multiple-collection-candidates-same-author-year': 'Duplicate author-year in library',
  'manuscript-bibliography-collision': 'Manuscript bibliography collision',
  'below-auto-approve-threshold': 'Below auto-approval threshold',
  'no-viable-candidate': 'No viable match',
};

function renderStatusBadge(status: ReconciliationStatus) {
  if (status === 'AUTO_APPROVED') {
    return (
      <span className="webapp-badge webapp-badge-ok">
        <CheckCircleIcon size={12} />
        <span>Auto-approved</span>
      </span>
    );
  }
  if (status === 'AMBIGUOUS') {
    return (
      <span className="webapp-badge webapp-badge-warn">
        <AlertTriangleIcon size={12} />
        <span>Ambiguous</span>
      </span>
    );
  }
  return (
    <span className="webapp-badge webapp-badge-danger">
      <XCircleIcon size={12} />
      <span>Unmatched</span>
    </span>
  );
}

function refOptionLabel(ref: CanonicalReference): string {
  const firstAuthor = ref.csl.author?.[0];
  const surname = firstAuthor?.family ?? firstAuthor?.literal ?? 'Unknown';
  const year = getReferenceYear(ref.csl) ?? 'n.d.';
  const title = (ref.csl.title ?? 'Untitled').slice(0, 72);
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
      <mark className="webapp-cite-mark">{target}</mark>
      {snippet.slice(idx + target.length)}
    </>
  );
}

export function WebReviewWorkspace({
  session,
  results,
  decisions,
  references,
  adapterMode,
  styleId,
  bibliographyOption,
  focusedParagraphIndex,
  onAdapterModeChange,
  onStyleIdChange,
  onBibliographyOptionChange,
  onFocusParagraph,
  onSelectCandidate,
  onSetAction,
  onBatchApproveGroup,
  onBulkSetAction,
  onGoToExport,
}: WebReviewWorkspaceProps) {
  const uid = useId();
  const styles = useMemo(() => listSupportedCslStyles(), []);
  const [statusFilter, setStatusFilter] = useState<'ALL' | ReconciliationStatus>('ALL');
  const [query, setQuery] = useState('');

  const counts = useMemo(() => summarizeWebCounts(results, decisions), [results, decisions]);

  const groupCounts = useMemo(() => {
    const map = new Map<string, number>();
    for (const r of results) {
      const key = r.occurrence.dedupGroupKey;
      map.set(key, (map.get(key) ?? 0) + 1);
    }
    return map;
  }, [results]);

  const filtered = useMemo(() => {
    const q = query.trim().toLowerCase();
    return results.filter((res) => {
      if (statusFilter !== 'ALL' && res.overallStatus !== statusFilter) return false;
      if (!q) return true;
      return `${res.occurrence.rawText} ${res.occurrence.contextSnippet}`
        .toLowerCase()
        .includes(q);
    });
  }, [results, statusFilter, query]);

  const unresolvedAmbiguous = useMemo(
    () =>
      results.filter(
        (res) =>
          res.overallStatus !== 'AUTO_APPROVED' &&
          !isWebOccurrenceResolved(res, decisions[res.occurrence.occurrenceId]),
      ),
    [results, decisions],
  );

  const handleJumpToNextAmbiguous = () => {
    const target = unresolvedAmbiguous[0];
    if (!target) return;
    if (statusFilter !== 'ALL' && statusFilter !== target.overallStatus) {
      setStatusFilter('ALL');
    }
    const el = document.getElementById(`mcr-web-card-${target.occurrence.occurrenceId}`);
    if (el && typeof el.scrollIntoView === 'function') {
      el.scrollIntoView({ behavior: 'smooth', block: 'center' });
    }
    onFocusParagraph(target.occurrence.paragraphIndex);
  };

  if (!session) {
    return (
      <section className="webapp-card">
        <h2 className="webapp-section-title">No Manuscript Loaded</h2>
        <p className="webapp-muted">
          Select a .docx manuscript or load the demonstration manuscript in Step 1 first.
        </p>
      </section>
    );
  }

  const totalSafe = Math.max(counts.total, 1);
  const pctApproved = Math.round((counts.approvedForExport / totalSafe) * 100);
  const pctPendingAmb = Math.round((unresolvedAmbiguous.length / totalSafe) * 100);
  const pctSkipped = Math.max(0, 100 - pctApproved - pctPendingAmb);

  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: '1rem' }}>
      <section className="webapp-card" aria-labelledby={`${uid}-settings-title`}>
        <div className="webapp-header-row">
          <div>
            <h2 id={`${uid}-settings-title`} className="webapp-section-title">
              Match Summary &amp; Output Configuration
            </h2>
            <p className="webapp-muted">
              Review ambiguous or unmatched citations below before converting your manuscript.
            </p>
          </div>
          <div className="webapp-btn-row">
            <span className="webapp-badge webapp-badge-info">
              {counts.approvedForExport} of {counts.total} Ready ({counts.total > 0 ? pctApproved : 0}%)
            </span>
            <button
              type="button"
              className="webapp-btn webapp-btn-primary"
              disabled={counts.approvedForExport === 0}
              onClick={onGoToExport}
            >
              Proceed to Convert &amp; Export ({counts.approvedForExport} Approved)
            </button>
          </div>
        </div>

        <div className="webapp-metrics">
          <div className="webapp-metric">
            <span className="webapp-metric-value">{counts.total}</span>
            <span className="webapp-metric-label">Detected</span>
          </div>
          <div className="webapp-metric">
            <span className="webapp-metric-value">{counts.autoApproved}</span>
            <span className="webapp-metric-label">
              <CheckCircleIcon size={12} style={{ color: 'var(--mcr-ok-accent)' }} />
              <span>Auto-approved</span>
            </span>
          </div>
          <div className="webapp-metric">
            <span className="webapp-metric-value">{counts.ambiguous}</span>
            <span className="webapp-metric-label">
              <AlertTriangleIcon size={12} style={{ color: 'var(--mcr-warn-accent)' }} />
              <span>Ambiguous</span>
            </span>
          </div>
          <div className="webapp-metric">
            <span className="webapp-metric-value">{counts.unmatched}</span>
            <span className="webapp-metric-label">
              <XCircleIcon size={12} style={{ color: 'var(--mcr-danger-accent)' }} />
              <span>Unmatched</span>
            </span>
          </div>
          <div className="webapp-metric">
            <span className="webapp-metric-value">{counts.approvedForExport}</span>
            <span className="webapp-metric-label">
              <CheckIcon size={12} style={{ color: 'var(--mcr-ok-accent)' }} />
              <span>Approved to convert</span>
            </span>
          </div>
        </div>

        {counts.total > 0 && (
          <div className="webapp-progress-wrap">
            <div
              className="webapp-progress-track"
              role="progressbar"
              aria-label="Manuscript citation readiness"
              aria-valuemin={0}
              aria-valuemax={counts.total}
              aria-valuenow={counts.approvedForExport}
            >
              <div className="webapp-progress-seg-ok" style={{ width: `${pctApproved}%` }} />
              <div className="webapp-progress-seg-warn" style={{ width: `${pctPendingAmb}%` }} />
              <div className="webapp-progress-seg-danger" style={{ width: `${pctSkipped}%` }} />
            </div>
            <div className="webapp-header-row">
              <span className="webapp-muted">
                {unresolvedAmbiguous.length === 0
                  ? 'All detected citations have an explicit decision.'
                  : `${unresolvedAmbiguous.length} citation(s) require manual review.`}
              </span>
              <div className="webapp-btn-row">
                {unresolvedAmbiguous.length > 0 && (
                  <button
                    type="button"
                    className="webapp-btn webapp-btn-sm"
                    onClick={handleJumpToNextAmbiguous}
                  >
                    Next Needs Review ({unresolvedAmbiguous.length})
                  </button>
                )}
                {onBulkSetAction && (
                  <>
                    <button
                      type="button"
                      className="webapp-btn webapp-btn-sm"
                      onClick={() => onBulkSetAction('approve-all-matched')}
                    >
                      Approve Top Candidate for All Matched
                    </button>
                    <button
                      type="button"
                      className="webapp-btn webapp-btn-sm"
                      onClick={() => onBulkSetAction('reset-auto-only')}
                    >
                      Reset to Auto-Approved Only
                    </button>
                  </>
                )}
              </div>
            </div>
          </div>
        )}

        <div className="webapp-grid-three">
          <div className="webapp-field">
            <label htmlFor={`${uid}-adapter-select`}>Citation Output Mode</label>
            <select
              id={`${uid}-adapter-select`}
              className="webapp-select"
              value={adapterMode}
              onChange={(e) => onAdapterModeChange(e.target.value as CitationAdapterMode | 'auto')}
            >
              <option value="auto">Auto (Native Mendeley Cite v3 if UUIDs present)</option>
              <option value="mendeley-cite">Mode 1: Native Mendeley Cite v3</option>
              <option value="csl-standalone">Mode 2: MCR-managed (Standalone CSL)</option>
            </select>
          </div>
          <div className="webapp-field">
            <label htmlFor={`${uid}-style`}>Initial Citation Style</label>
            <select
              id={`${uid}-style`}
              className="webapp-select"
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
          <div className="webapp-field">
            <label htmlFor={`${uid}-bib`}>Bibliography Handling</label>
            <select
              id={`${uid}-bib`}
              className="webapp-select"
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
      </section>

      <div className="webapp-review-split">
        <section className="webapp-card" aria-labelledby={`${uid}-queue-title`}>
          <div className="webapp-header-row">
            <h2 id={`${uid}-queue-title`} className="webapp-section-title">
              Citation Review Queue ({filtered.length}/{results.length})
            </h2>
            <div className="webapp-chip-row">
              {(
                [
                  ['ALL', `All (${counts.total})`],
                  ['AMBIGUOUS', `Needs Review (${counts.ambiguous})`],
                  ['UNMATCHED', `Unmatched (${counts.unmatched})`],
                  ['AUTO_APPROVED', `Auto-approved (${counts.autoApproved})`],
                ] as const
              ).map(([val, label]) => (
                <button
                  key={val}
                  type="button"
                  className={`webapp-btn webapp-btn-sm${
                    statusFilter === val ? ' webapp-btn-primary' : ''
                  }`}
                  aria-pressed={statusFilter === val}
                  onClick={() => setStatusFilter(val)}
                >
                  {label}
                </button>
              ))}
            </div>
          </div>

          <div role="search" aria-label="Filter citation occurrences">
            <div className="webapp-field">
              <label htmlFor={`${uid}-query`} className="visually-hidden">
                Search occurrences
              </label>
              <div className="webapp-search-wrap">
                <SearchIcon size={15} className="webapp-search-icon" />
                <input
                  id={`${uid}-query`}
                  className="webapp-input webapp-input-search"
                  type="search"
                  value={query}
                  onChange={(e) => setQuery(e.target.value)}
                  placeholder="Filter citations by author surname, year, or sentence context…"
                />
              </div>
            </div>
          </div>

          {references.length === 0 ? (
            <div className="webapp-empty-state">
              Load a reference library in Step 2 to match and score detected citations.
            </div>
          ) : filtered.length === 0 ? (
            <div className="webapp-empty-state">No citations match the current filter.</div>
          ) : (
            <ul className="webapp-list">
              {filtered.map((res) => {
                const occ = res.occurrence;
                const decision = decisions[occ.occurrenceId];
                const repeatCount = groupCounts.get(occ.dedupGroupKey) ?? 1;
                const resolved = isWebOccurrenceResolved(res, decision);
                const cardAccent = resolved
                  ? 'approved'
                  : res.overallStatus === 'AMBIGUOUS'
                    ? 'ambiguous'
                    : 'unmatched';

                return (
                  <li key={occ.occurrenceId} id={`mcr-web-card-${occ.occurrenceId}`}>
                    <article
                      className="webapp-card webapp-cite-card"
                      data-status={cardAccent}
                      aria-label={`Citation ${occ.rawText}`}
                    >
                      <div className="webapp-header-row">
                        <h3 className="webapp-card-title">{occ.rawText}</h3>
                        <div className="webapp-chip-row">
                          {renderStatusBadge(res.overallStatus)}
                          <span
                            className={`webapp-badge ${
                              resolved ? 'webapp-badge-ok' : 'webapp-badge-info'
                            }`}
                          >
                            {resolved ? (
                              <>
                                <CheckIcon size={11} />
                                <span>Approved</span>
                              </>
                            ) : (
                              <span>Skipped</span>
                            )}
                          </span>
                        </div>
                      </div>

                      <p className="webapp-snippet">
                        {renderHighlightedSnippet(occ.contextSnippet, occ.rawText)}
                      </p>

                      <div className="webapp-chip-row">
                        <span className="webapp-badge webapp-badge-info">
                          Para {occ.paragraphIndex + 1} · {occ.containerKind} · {occ.mode}
                        </span>
                        {occ.items.some((i) => Boolean(i.enrichment)) && (
                          <span className="webapp-badge webapp-badge-ok">
                            <CheckIcon size={11} />
                            <span>Enriched from References</span>
                          </span>
                        )}
                        {repeatCount > 1 && (
                          <span className="webapp-badge webapp-badge-warn">
                            <RepeatIcon size={11} />
                            <span>Appears {repeatCount}× in manuscript</span>
                          </span>
                        )}
                      </div>

                      {res.itemResults.map((itemRes) => {
                        const selectedRef = decision?.selectedRefByItemIndex[itemRes.itemIndex];
                        const selectedKey = selectedRef?.source_record_key ?? '';
                        const breakdown = itemRes.topCandidate?.featureBreakdown ?? [];
                        const captionId = `${uid}-score-cap-${occ.occurrenceId}-${itemRes.itemIndex}`;
                        const topScore = itemRes.topCandidate?.score ?? 0;

                        return (
                          <div
                            key={`${occ.occurrenceId}-${itemRes.itemIndex}`}
                            className="webapp-item-box"
                          >
                            <div className="webapp-header-row">
                              <strong style={{ fontSize: '0.84rem' }}>
                                Item {itemRes.itemIndex + 1}:{' '}
                                {itemRes.extractedItem.firstAuthorSurname} (
                                {itemRes.extractedItem.year}
                                {itemRes.extractedItem.yearSuffix})
                              </strong>
                              <span className="webapp-muted">
                                {itemRes.profile === 'profile-a-enriched'
                                  ? 'Profile A (Enriched)'
                                  : 'Profile B (Author-Year)'}
                                {itemRes.topCandidate ? (
                                  <>
                                    {' · '}
                                    <span className="webapp-score-meter" aria-hidden="true">
                                      <span
                                        className="webapp-score-fill"
                                        style={{ width: `${Math.min(100, Math.max(0, topScore))}%` }}
                                      />
                                    </span>{' '}
                                    <strong>{topScore}</strong>/100
                                  </>
                                ) : (
                                  ''
                                )}
                                {itemRes.marginOverSecond !== null
                                  ? ` · Margin +${itemRes.marginOverSecond}`
                                  : ''}
                              </span>
                            </div>

                            {itemRes.reasons.length > 0 && (
                              <div className="webapp-chip-row">
                                {itemRes.reasons.map((reason) => (
                                  <span key={reason} className="webapp-badge webapp-badge-warn">
                                    <AlertTriangleIcon size={11} />
                                    <span>{REASON_LABELS[reason]}</span>
                                  </span>
                                ))}
                              </div>
                            )}

                            <div className="webapp-field">
                              <label
                                htmlFor={`${uid}-pick-${occ.occurrenceId}-${itemRes.itemIndex}`}
                              >
                                Matched reference
                              </label>
                              <select
                                id={`${uid}-pick-${occ.occurrenceId}-${itemRes.itemIndex}`}
                                className="webapp-select"
                                value={selectedKey}
                                onChange={(e) => {
                                  const picked =
                                    itemRes.candidates.find(
                                      (c) => c.reference.source_record_key === e.target.value,
                                    )?.reference ??
                                    references.find((r) => r.source_record_key === e.target.value);
                                  if (picked) {
                                    onSelectCandidate(occ.occurrenceId, itemRes.itemIndex, picked);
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

                            {selectedRef && (
                              <div className="webapp-header-row">
                                <span className="webapp-muted">
                                  Selected: <strong>{selectedRef.csl.title ?? 'Untitled'}</strong>
                                  {selectedRef.csl['container-title']
                                    ? ` · ${selectedRef.csl['container-title']}`
                                    : ''}
                                </span>
                                {selectedRef.doi && (
                                  <a
                                    className="webapp-doi-link"
                                    href={`https://doi.org/${encodeURI(selectedRef.doi)}`}
                                    target="_blank"
                                    rel="noopener noreferrer"
                                  >
                                    <span>Verify DOI</span>
                                    <ExternalLinkIcon size={11} />
                                  </a>
                                )}
                              </div>
                            )}

                            {breakdown.length > 0 && (
                              <details className="mcr-ui-disclosure">
                                <summary>
                                  <span>Matching evidence breakdown</span>
                                  <ChevronDownIcon className="mcr-ui-disclosure-chevron" />
                                </summary>
                                <div className="mcr-ui-disclosure-body" style={{ padding: 0 }}>
                                  <div
                                    tabIndex={0}
                                    role="region"
                                    aria-labelledby={captionId}
                                    className="webapp-table-wrapper"
                                    style={{ border: 0, borderRadius: 0 }}
                                  >
                                    <table className="webapp-table">
                                      <caption id={captionId}>
                                        Dynamic renormalized scoring breakdown
                                      </caption>
                                      <thead>
                                        <tr>
                                          <th scope="col">Feature</th>
                                          <th scope="col">Weight</th>
                                          <th scope="col">Similarity</th>
                                          <th scope="col">Points</th>
                                        </tr>
                                      </thead>
                                      <tbody>
                                        {breakdown.map((f) => (
                                          <tr key={f.feature}>
                                            <th scope="row">{f.feature}</th>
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

                      <div className="webapp-btn-row">
                        <button
                          type="button"
                          className="webapp-btn webapp-btn-sm webapp-btn-primary"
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
                          className="webapp-btn webapp-btn-sm"
                          onClick={() => onSetAction(occ.occurrenceId, 'skip')}
                        >
                          Skip
                        </button>
                        {repeatCount > 1 && (
                          <button
                            type="button"
                            className="webapp-btn webapp-btn-sm"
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
                        <button
                          type="button"
                          className="webapp-btn webapp-btn-sm"
                          onClick={() => onFocusParagraph(occ.paragraphIndex)}
                        >
                          Preview in Manuscript
                        </button>
                      </div>
                    </article>
                  </li>
                );
              })}
            </ul>
          )}
        </section>

        <aside
          className="webapp-card webapp-sticky-aside"
          aria-labelledby={`${uid}-preview-title`}
        >
          <h2 id={`${uid}-preview-title`} className="webapp-section-title">
            Manuscript Context Preview
          </h2>
          <p className="webapp-muted">
            Select <strong>Preview in Manuscript</strong> on any citation to highlight its source
            paragraph. Dashed borders indicate protected bibliography paragraphs.
          </p>
          <ol className="webapp-preview-list">
            {session.paragraphs.map((para) => {
              const isFocused = focusedParagraphIndex === para.paragraphIndex;
              return (
                <li
                  key={para.paragraphIndex}
                  id={`mcr-preview-p-${para.paragraphIndex}`}
                  className={`webapp-preview-para${
                    isFocused ? ' webapp-preview-para-active' : ''
                  }${para.isBibliography ? ' webapp-preview-para-bib' : ''}`}
                >
                  <div className="webapp-chip-row" style={{ marginBottom: '0.25rem' }}>
                    <span className="webapp-badge webapp-badge-info">
                      P{para.paragraphIndex + 1} · {para.containerKind}
                    </span>
                    {para.isBibliography && (
                      <span className="webapp-badge webapp-badge-ok">Protected Bibliography</span>
                    )}
                    {isFocused && (
                      <span className="webapp-badge webapp-badge-warn">
                        <StatusDotIcon size={7} />
                        <span>Selected Citation</span>
                      </span>
                    )}
                  </div>
                  <p style={{ margin: 0 }}>{para.text || '(empty paragraph)'}</p>
                </li>
              );
            })}
          </ol>
        </aside>
      </div>
    </div>
  );
}
