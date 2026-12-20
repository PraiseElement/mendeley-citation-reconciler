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
  'doi-conflict': '⚠ DOI conflict',
  'year-mismatch': '⚠ Year mismatch',
  'margin-below-15': '⚠ Lead < 15 pts',
  'multiple-collection-candidates-same-author-year': '⚠ Duplicate author-year in collection',
  'manuscript-bibliography-collision': '⚠ Manuscript bibliography collision',
  'below-auto-approve-threshold': '⚠ Below threshold',
  'no-viable-candidate': '✕ No viable match',
};

function badgeForStatus(status: ReconciliationStatus): { cls: string; label: string } {
  if (status === 'AUTO_APPROVED') {
    return { cls: 'webapp-badge webapp-badge-ok', label: '✓ Auto-approved' };
  }
  if (status === 'AMBIGUOUS') {
    return { cls: 'webapp-badge webapp-badge-warn', label: '⚠ Ambiguous' };
  }
  return { cls: 'webapp-badge webapp-badge-danger', label: '✕ Unmatched' };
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
          Upload a .docx manuscript or click Load Demo Manuscript &amp; Library in Step 1 first.
        </p>
      </section>
    );
  }

  const totalSafe = Math.max(counts.total, 1);
  const pctApproved = Math.round((counts.approvedForExport / totalSafe) * 100);
  const pctPendingAmb = Math.round((unresolvedAmbiguous.length / totalSafe) * 100);
  const pctSkipped = Math.max(0, 100 - pctApproved - pctPendingAmb);

  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: '1.1rem' }}>
      <section className="webapp-card" aria-labelledby={`${uid}-settings-title`}>
        <div className="webapp-header-row">
          <h2 id={`${uid}-settings-title`} className="webapp-section-title">
            Output Settings &amp; Match Summary
          </h2>
          <span className="webapp-badge webapp-badge-info">
            {counts.approvedForExport}/{counts.total} Ready ({counts.total > 0 ? pctApproved : 0}%)
          </span>
        </div>

        <div className="webapp-metrics">
          <div className="webapp-metric">
            <span className="webapp-metric-value">{counts.total}</span>
            <span className="webapp-metric-label">Detected</span>
          </div>
          <div className="webapp-metric">
            <span className="webapp-metric-value">{counts.autoApproved}</span>
            <span className="webapp-metric-label">✓ Auto-approved</span>
          </div>
          <div className="webapp-metric">
            <span className="webapp-metric-value">{counts.ambiguous}</span>
            <span className="webapp-metric-label">⚠ Ambiguous</span>
          </div>
          <div className="webapp-metric">
            <span className="webapp-metric-value">{counts.unmatched}</span>
            <span className="webapp-metric-label">✕ Unmatched</span>
          </div>
          <div className="webapp-metric">
            <span className="webapp-metric-value">{counts.approvedForExport}</span>
            <span className="webapp-metric-label">✓ Ready to convert</span>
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
                  ? 'All reviewable citations have an explicit decision.'
                  : `${unresolvedAmbiguous.length} citation(s) still awaiting human review.`}
              </span>
              <div className="webapp-btn-row">
                {unresolvedAmbiguous.length > 0 && (
                  <button
                    type="button"
                    className="webapp-btn webapp-btn-sm"
                    onClick={handleJumpToNextAmbiguous}
                  >
                    Jump to Next Needs Review ({unresolvedAmbiguous.length})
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
                      Reset to Strict Auto-Approved Only
                    </button>
                  </>
                )}
              </div>
            </div>
          </div>
        )}

        <fieldset className="webapp-fieldset">
          <legend>Citation Adapter Mode</legend>
          <label className="webapp-radio-label">
            <input
              type="radio"
              name={`${uid}-mode`}
              checked={adapterMode === 'auto'}
              onChange={() => onAdapterModeChange('auto')}
            />
            <span>
              <strong>Auto (Recommended)</strong> — Native Mendeley Cite v3 when every approved item
              has a Mendeley UUID, else honest Mode 2 fallback.
            </span>
          </label>
          <label className="webapp-radio-label">
            <input
              type="radio"
              name={`${uid}-mode`}
              checked={adapterMode === 'mendeley-cite'}
              onChange={() => onAdapterModeChange('mendeley-cite')}
            />
            <span>
              <strong>Mode 1: Mendeley Cite v3</strong> — Native Content Controls + webextension
              metadata.
            </span>
          </label>
          <label className="webapp-radio-label">
            <input
              type="radio"
              name={`${uid}-mode`}
              checked={adapterMode === 'csl-standalone'}
              onChange={() => onAdapterModeChange('csl-standalone')}
            />
            <span>
              <strong>Mode 2: MCR-managed (Standalone CSL)</strong> — Offline `citeproc-js` style
              switching without spoofed Mendeley IDs.
            </span>
          </label>
        </fieldset>

        <div className="webapp-grid-two">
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

        <div className="webapp-btn-row">
          <button
            type="button"
            className="webapp-btn webapp-btn-primary"
            disabled={counts.approvedForExport === 0}
            onClick={onGoToExport}
          >
            Proceed to Convert &amp; Export ({counts.approvedForExport} Approved)
          </button>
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
                  ['AMBIGUOUS', `⚠ Ambiguous (${counts.ambiguous})`],
                  ['UNMATCHED', `✕ Unmatched (${counts.unmatched})`],
                  ['AUTO_APPROVED', `✓ Auto (${counts.autoApproved})`],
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
            <div className="webapp-grid-two">
              <div className="webapp-field">
                <label htmlFor={`${uid}-status`}>Status filter</label>
                <select
                  id={`${uid}-status`}
                  className="webapp-select"
                  value={statusFilter}
                  onChange={(e) => setStatusFilter(e.target.value as 'ALL' | ReconciliationStatus)}
                >
                  <option value="ALL">All statuses</option>
                  <option value="AMBIGUOUS">⚠ Ambiguous only</option>
                  <option value="UNMATCHED">✕ Unmatched only</option>
                  <option value="AUTO_APPROVED">✓ Auto-approved only</option>
                </select>
              </div>
              <div className="webapp-field">
                <label htmlFor={`${uid}-query`}>Search occurrences</label>
                <input
                  id={`${uid}-query`}
                  className="webapp-input"
                  type="search"
                  value={query}
                  onChange={(e) => setQuery(e.target.value)}
                  placeholder="Search author surname, year, or sentence context…"
                />
              </div>
            </div>
          </div>

          {references.length === 0 ? (
            <p className="webapp-muted">Load a reference library in Step 2 to rank matches.</p>
          ) : (
            <ul className="webapp-list">
              {filtered.map((res) => {
                const occ = res.occurrence;
                const decision = decisions[occ.occurrenceId];
                const badge = badgeForStatus(res.overallStatus);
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
                          <span className={badge.cls}>{badge.label}</span>
                          <span
                            className={`webapp-badge ${
                              resolved ? 'webapp-badge-ok' : 'webapp-badge-info'
                            }`}
                          >
                            {resolved ? '✓ Will Convert' : '— Skipped'}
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
                            ★ Enriched from References
                          </span>
                        )}
                        {repeatCount > 1 && (
                          <span className="webapp-badge webapp-badge-warn">
                            ↺ Appears {repeatCount}× in manuscript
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
                              <strong>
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
                                  ? ` · Lead +${itemRes.marginOverSecond}`
                                  : ''}
                              </span>
                            </div>

                            {itemRes.reasons.length > 0 && (
                              <div className="webapp-chip-row">
                                {itemRes.reasons.map((reason) => (
                                  <span key={reason} className="webapp-badge webapp-badge-warn">
                                    {REASON_LABELS[reason]}
                                  </span>
                                ))}
                              </div>
                            )}

                            <div className="webapp-field">
                              <label
                                htmlFor={`${uid}-pick-${occ.occurrenceId}-${itemRes.itemIndex}`}
                              >
                                Select matching reference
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
                                    ↗ Verify DOI
                                  </a>
                                )}
                              </div>
                            )}

                            {breakdown.length > 0 && (
                              <details>
                                <summary className="webapp-muted" style={{ cursor: 'pointer' }}>
                                  Feature score breakdown
                                </summary>
                                <div
                                  tabIndex={0}
                                  role="region"
                                  aria-labelledby={captionId}
                                  className="webapp-table-wrapper"
                                  style={{ marginTop: '0.4rem' }}
                                >
                                  <table className="webapp-table">
                                    <caption id={captionId}>
                                      Dynamic renormalized scoring breakdown
                                    </caption>
                                    <thead>
                                      <tr>
                                        <th scope="col">Feature</th>
                                        <th scope="col">Renorm. Wt.</th>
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
                              </details>
                            )}
                          </div>
                        );
                      })}

                      <div className="webapp-btn-row">
                        <button
                          type="button"
                          className="webapp-btn webapp-btn-sm"
                          onClick={() => onFocusParagraph(occ.paragraphIndex)}
                        >
                          Preview in Manuscript
                        </button>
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
            In-Browser Manuscript Context Preview
          </h2>
          <p className="webapp-muted">
            Click <strong>Preview in Manuscript</strong> on any citation card to inspect its full
            paragraph. Dashed paragraphs mark your protected plain-text bibliography.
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
                      <span className="webapp-badge webapp-badge-warn">● Selected Citation</span>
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
