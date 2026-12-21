import { useEffect, useId, useMemo, useState } from 'react';
import JSZip from 'jszip';
import {
  decodeXmlBytes,
  exportAuditReportCsv,
  exportAuditReportJson,
  getAttr,
  getDirectChildren,
  getLocalName,
  listSupportedCslStyles,
  MCR_STANDALONE_BIBLIOGRAPHY_TAG,
  MCR_STANDALONE_CITATION_TAG_PREFIX,
  MENDELEY_BIBLIOGRAPHY_TAG,
  MENDELEY_CITATION_TAG_PREFIX,
  parseXmlDocument,
  type ApplyReconciledCitationsResult,
  type RichTextSegment,
  type SwitchStyleResult,
  type XmlElement,
} from '@mcr/core';
import {
  CheckCircleIcon,
  CheckIcon,
  DownloadIcon,
  ExternalLinkIcon,
  RefreshIcon,
  ShieldCheckIcon,
  XCircleIcon,
} from '@mcr/ui';

export interface WebExportPayload {
  kind: 'docx' | 'csv' | 'json';
  fileName: string;
  content: Uint8Array | string;
}

export interface WebExportAndStylePanelProps {
  fileName: string;
  approvedCount: number;
  skippedCount: number;
  activeStyleId: string;
  lastConvertResult: ApplyReconciledCitationsResult | null;
  lastStyleResult: SwitchStyleResult | null;
  staleError: string | null;
  isBusy: boolean;
  onConvert: () => void;
  onRescan: () => void;
  onSwitchStyle: (targetStyleId: string) => void;
  onExport?: (payload: WebExportPayload) => void;
}

function triggerBrowserDownload(blob: Blob, fileName: string): void {
  if (typeof URL === 'undefined' || typeof URL.createObjectURL !== 'function') {
    return;
  }
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement('a');
  anchor.href = url;
  anchor.download = fileName;
  document.body.appendChild(anchor);
  anchor.click();
  anchor.remove();
  setTimeout(() => {
    try {
      URL.revokeObjectURL(url);
    } catch {
      // Ignore revoke failures.
    }
  }, 500);
}

interface ExtractedDocPreview {
  citations: string[];
  bibliographyEntries: RichTextSegment[][];
}

function extractParagraphSegments(pEl: XmlElement): RichTextSegment[] {
  const segs: RichTextSegment[] = [];
  for (let i = 0; i < pEl.childNodes.length; i += 1) {
    const child = pEl.childNodes.item(i);
    if (!child || child.nodeType !== 1) continue;
    const el = child as XmlElement;
    if (getLocalName(el) !== 'r') continue;
    const rPr = getDirectChildren(el, 'rPr')[0];
    const italic = rPr ? getDirectChildren(rPr, 'i').length > 0 : false;
    const bold = rPr ? getDirectChildren(rPr, 'b').length > 0 : false;
    const va = rPr ? getDirectChildren(rPr, 'vertAlign')[0] : undefined;
    const superscript = va ? getAttr(va, 'val') === 'superscript' : false;
    for (let j = 0; j < el.childNodes.length; j += 1) {
      const rChild = el.childNodes.item(j);
      if (!rChild || rChild.nodeType !== 1) continue;
      const rLocal = getLocalName(rChild as XmlElement);
      if (rLocal === 't') {
        segs.push({ text: rChild.textContent ?? '', italic, bold, superscript });
      } else if (rLocal === 'tab') {
        segs.push({ text: ' ' });
      }
    }
  }
  return segs;
}

async function extractDocumentPreviews(docxBytes: Uint8Array): Promise<ExtractedDocPreview> {
  const zip = await JSZip.loadAsync(docxBytes);
  const docEntry = zip.file('word/document.xml');
  if (!docEntry) return { citations: [], bibliographyEntries: [] };
  const { text } = decodeXmlBytes(await docEntry.async('uint8array'));
  const doc = parseXmlDocument(text);
  const citations: string[] = [];
  const bibliographyEntries: RichTextSegment[][] = [];

  function walkText(el: XmlElement): string {
    let out = '';
    for (let i = 0; i < el.childNodes.length; i += 1) {
      const child = el.childNodes.item(i);
      if (!child || child.nodeType !== 1) continue;
      const childEl = child as XmlElement;
      if (getLocalName(childEl) === 't') {
        out += childEl.textContent ?? '';
      } else {
        out += walkText(childEl);
      }
    }
    return out;
  }

  function walk(el: XmlElement): void {
    if (getLocalName(el) === 'sdt') {
      const sdtPr = getDirectChildren(el, 'sdtPr')[0];
      const sdtContent = getDirectChildren(el, 'sdtContent')[0];
      const tagEl = sdtPr ? getDirectChildren(sdtPr, 'tag')[0] : undefined;
      const tagVal = tagEl ? (getAttr(tagEl, 'val') ?? '') : '';
      if (
        sdtContent &&
        (tagVal.startsWith(MENDELEY_CITATION_TAG_PREFIX) ||
          tagVal.startsWith(MCR_STANDALONE_CITATION_TAG_PREFIX))
      ) {
        const rendered = walkText(sdtContent).trim();
        if (rendered) citations.push(rendered);
        return;
      }
      if (
        sdtContent &&
        (tagVal === MENDELEY_BIBLIOGRAPHY_TAG || tagVal === MCR_STANDALONE_BIBLIOGRAPHY_TAG)
      ) {
        const paras = getDirectChildren(sdtContent, 'p');
        for (const p of paras) {
          const segs = extractParagraphSegments(p);
          if (segs.some((s) => s.text.trim().length > 0)) {
            bibliographyEntries.push(segs);
          }
        }
        return;
      }
    }
    for (let i = 0; i < el.childNodes.length; i += 1) {
      const child = el.childNodes.item(i);
      if (child && child.nodeType === 1) {
        walk(child as XmlElement);
      }
    }
  }

  if (doc.documentElement) {
    walk(doc.documentElement);
  }
  return { citations, bibliographyEntries };
}

function renderRichSegments(segments: RichTextSegment[]) {
  return segments.map((seg, idx) => {
    let node: React.ReactNode = seg.text;
    if (seg.italic) node = <em key={`i-${idx}`}>{node}</em>;
    if (seg.bold) node = <strong key={`b-${idx}`}>{node}</strong>;
    if (seg.superscript) node = <sup key={`s-${idx}`}>{node}</sup>;
    return <span key={idx}>{node}</span>;
  });
}

export function WebExportAndStylePanel({
  fileName,
  approvedCount,
  skippedCount,
  activeStyleId,
  lastConvertResult,
  lastStyleResult,
  staleError,
  isBusy,
  onConvert,
  onRescan,
  onSwitchStyle,
  onExport,
}: WebExportAndStylePanelProps) {
  const uid = useId();
  const styles = useMemo(() => listSupportedCslStyles(), []);
  const [docPreview, setDocPreview] = useState<ExtractedDocPreview>({
    citations: [],
    bibliographyEntries: [],
  });

  const activeBytes = lastStyleResult?.updatedBytes ?? lastConvertResult?.reconciledBytes ?? null;
  const baseName = fileName.replace(/\.docx$/i, '') || 'manuscript';
  const activeStyleTitle =
    styles.find((s) => s.key === activeStyleId)?.descriptor.title ?? activeStyleId;

  useEffect(() => {
    if (!activeBytes) {
      setDocPreview({ citations: [], bibliographyEntries: [] });
      return;
    }
    let cancelled = false;
    void extractDocumentPreviews(activeBytes).then((preview) => {
      if (!cancelled) {
        setDocPreview(preview);
      }
    });
    return () => {
      cancelled = true;
    };
  }, [activeBytes]);

  const handleDownloadDocx = () => {
    if (!activeBytes) return;
    const copy = new Uint8Array(activeBytes);
    const outName = `${baseName}-reconciled.docx`;
    onExport?.({ kind: 'docx', fileName: outName, content: copy });
    triggerBrowserDownload(
      new Blob([copy], {
        type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      }),
      outName,
    );
  };

  const handleDownloadCsv = () => {
    if (!lastConvertResult) return;
    const csv = exportAuditReportCsv(lastConvertResult.auditReport);
    const outName = `${baseName}-audit.csv`;
    onExport?.({ kind: 'csv', fileName: outName, content: csv });
    triggerBrowserDownload(new Blob([csv], { type: 'text/csv;charset=utf-8' }), outName);
  };

  const handleDownloadJson = () => {
    if (!lastConvertResult) return;
    const json = exportAuditReportJson(lastConvertResult.auditReport);
    const outName = `${baseName}-audit.json`;
    onExport?.({ kind: 'json', fileName: outName, content: json });
    triggerBrowserDownload(new Blob([json], { type: 'application/json;charset=utf-8' }), outName);
  };

  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: '1rem' }}>
      {staleError && (
        <div className="webapp-banner webapp-banner-danger" role="alert">
          <strong>Document Checksum Mismatch:</strong> {staleError}
          <div className="webapp-btn-row" style={{ marginTop: '0.5rem' }}>
            <button
              type="button"
              className="webapp-btn webapp-btn-sm webapp-btn-primary"
              onClick={onRescan}
            >
              <RefreshIcon size={13} />
              <span>Rescan Manuscript</span>
            </button>
          </div>
        </div>
      )}

      <section className="webapp-card" aria-labelledby={`${uid}-convert-title`}>
        <div className="webapp-header-row">
          <div>
            <h2 id={`${uid}-convert-title`} className="webapp-section-title">
              Convert &amp; Export Manuscript
            </h2>
            <p className="webapp-muted">
              Writes smart citation controls into a non-destructive copy of{' '}
              <strong>{fileName}</strong> and verifies OOXML structural integrity.
            </p>
          </div>
          {lastConvertResult && (
            <button
              type="button"
              className="webapp-btn webapp-btn-primary"
              onClick={handleDownloadDocx}
            >
              <DownloadIcon size={15} />
              <span>Quick Download (.docx)</span>
            </button>
          )}
        </div>

        <div className="webapp-metrics">
          <div className="webapp-metric">
            <span className="webapp-metric-value">
              {lastConvertResult ? lastConvertResult.auditReport.totalConverted : approvedCount}
            </span>
            <span className="webapp-metric-label">
              {lastConvertResult ? 'Citations converted' : 'Approved to convert'}
            </span>
          </div>
          <div className="webapp-metric">
            <span className="webapp-metric-value">{skippedCount}</span>
            <span className="webapp-metric-label">Citations skipped</span>
          </div>
          <div className="webapp-metric">
            <span className="webapp-metric-value" style={{ fontSize: '1.02rem' }}>
              {activeStyleTitle}
            </span>
            <span className="webapp-metric-label">Citation style</span>
          </div>
          <div className="webapp-metric">
            <span className="webapp-metric-value" style={{ fontSize: '0.96rem' }}>
              {lastConvertResult ? lastConvertResult.managedLabel : 'Pending conversion'}
            </span>
            <span className="webapp-metric-label">Output mode</span>
          </div>
          <div className="webapp-metric">
            <span className="webapp-metric-value" style={{ fontSize: '0.96rem' }}>
              {!lastConvertResult
                ? 'Awaiting run'
                : lastConvertResult.preservation.passed
                  ? 'Verified'
                  : 'Attention needed'}
            </span>
            <span className="webapp-metric-label">Preservation check</span>
          </div>
        </div>

        <div className="webapp-btn-row">
          <button
            type="button"
            className="webapp-btn webapp-btn-primary"
            disabled={isBusy || approvedCount === 0}
            onClick={onConvert}
          >
            {isBusy ? 'Processing…' : `Convert ${approvedCount} Citations`}
          </button>
        </div>
      </section>

      <section className="webapp-card" aria-labelledby={`${uid}-style-title`}>
        <h2 id={`${uid}-style-title`} className="webapp-section-title">
          Citation Style Switcher ({styles.length} Formats)
        </h2>
        <p className="webapp-muted">
          Switch between {styles.length} author-date and numbered journal formats after conversion;
          both in-text citations and the generated bibliography update inside the exported document.
        </p>

        <div className="webapp-field" style={{ maxWidth: '24rem' }}>
          <label htmlFor={`${uid}-quick-style-select`}>Quick style selector</label>
          <select
            id={`${uid}-quick-style-select`}
            className="webapp-select"
            value={activeStyleId}
            disabled={isBusy || !lastConvertResult}
            onChange={(e) => onSwitchStyle(e.target.value)}
          >
            <optgroup label="Author-Date & Humanities">
              {styles
                .filter((s) => s.descriptor.format === 'author-date')
                .map((s) => (
                  <option key={s.key} value={s.key}>
                    {s.descriptor.title}
                  </option>
                ))}
            </optgroup>
            <optgroup label="Numbered & Medical / STEM">
              {styles
                .filter((s) => s.descriptor.format === 'numeric')
                .map((s) => (
                  <option key={s.key} value={s.key}>
                    {s.descriptor.title}
                  </option>
                ))}
            </optgroup>
          </select>
        </div>

        <div style={{ display: 'flex', flexDirection: 'column', gap: '0.6rem' }}>
          <div>
            <span
              className="webapp-muted"
              style={{
                display: 'block',
                fontSize: '0.72rem',
                fontWeight: 700,
                textTransform: 'uppercase',
                letterSpacing: '0.04em',
                marginBottom: '0.3rem',
              }}
            >
              Author-Date &amp; Humanities
            </span>
            <div className="webapp-btn-row">
              {styles
                .filter((s) => s.descriptor.format === 'author-date')
                .map((style) => (
                  <button
                    key={style.key}
                    type="button"
                    className={`webapp-btn webapp-btn-sm${
                      activeStyleId === style.key ? ' webapp-btn-primary' : ''
                    }`}
                    disabled={isBusy || !lastConvertResult}
                    aria-pressed={activeStyleId === style.key}
                    onClick={() => onSwitchStyle(style.key)}
                  >
                    {style.descriptor.title}
                  </button>
                ))}
            </div>
          </div>

          <div>
            <span
              className="webapp-muted"
              style={{
                display: 'block',
                fontSize: '0.72rem',
                fontWeight: 700,
                textTransform: 'uppercase',
                letterSpacing: '0.04em',
                marginBottom: '0.3rem',
              }}
            >
              Numbered &amp; Medical / STEM
            </span>
            <div className="webapp-btn-row">
              {styles
                .filter((s) => s.descriptor.format === 'numeric')
                .map((style) => (
                  <button
                    key={style.key}
                    type="button"
                    className={`webapp-btn webapp-btn-sm${
                      activeStyleId === style.key ? ' webapp-btn-primary' : ''
                    }`}
                    disabled={isBusy || !lastConvertResult}
                    aria-pressed={activeStyleId === style.key}
                    onClick={() => onSwitchStyle(style.key)}
                  >
                    {style.descriptor.title}
                  </button>
                ))}
            </div>
          </div>
        </div>
        {lastStyleResult && (
          <p className="webapp-muted">
            Switched to <strong>{lastStyleResult.styleId}</strong> · Updated{' '}
            {lastStyleResult.updatedCitationCount} citations
            {lastStyleResult.updatedBibliography ? ' and bibliography' : ''}.
          </p>
        )}

        <div className="webapp-support-note" style={{ alignItems: 'flex-start' }}>
          <div style={{ display: 'flex', flexDirection: 'column', gap: '0.42rem', width: '100%' }}>
            <div>
              <strong>Need another journal format? Continue in Mendeley Cite (8,000+ styles):</strong>{' '}
              {lastConvertResult?.adapterMode === 'csl-standalone'
                ? 'Offline RIS/BibTeX exports use MCR Standalone CSL controls for the 16 built-in styles above. To switch into 8,000+ specialized journal styles in Mendeley Cite, connect your Mendeley API library in Step 2 before converting, download the reconciled .docx, and open References -> Mendeley Cite -> Citation Settings in Microsoft Word.'
                : 'Download your reconciled .docx, open it in Microsoft Word, and launch References -> Mendeley Cite -> Citation Settings -> Change citation style to apply any of Mendeley Cite’s 8,000+ journal styles (supported natively on Mendeley-UUID exports).'}
            </div>
            <div className="webapp-btn-row">
              <a
                href="https://appsource.microsoft.com/en-us/product/office/WA104382081"
                target="_blank"
                rel="noopener noreferrer"
                className="webapp-btn webapp-btn-sm"
                style={{ textDecoration: 'none' }}
              >
                <span>Open Mendeley Cite on AppSource</span>
                <ExternalLinkIcon size={12} />
              </a>
              <a
                href="https://www.mendeley.com/reference-management/mendeley-cite"
                target="_blank"
                rel="noopener noreferrer"
                className="webapp-btn webapp-btn-sm"
                style={{ textDecoration: 'none' }}
              >
                <span>Mendeley Cite Guide</span>
                <ExternalLinkIcon size={12} />
              </a>
            </div>
          </div>
        </div>

        {docPreview.citations.length > 0 && (
          <div>
            <h3 className="webapp-card-title" style={{ marginBottom: '0.4rem' }}>
              Formatted In-Text Citations Preview ({activeStyleId})
            </h3>
            <div className="webapp-chip-row">
              {docPreview.citations.map((text, idx) => (
                <span key={`${idx}-${text}`} className="webapp-badge webapp-badge-info">
                  {text}
                </span>
              ))}
            </div>
          </div>
        )}

        {docPreview.bibliographyEntries.length > 0 && (
          <div>
            <h3 className="webapp-card-title" style={{ marginBottom: '0.4rem' }}>
              Formatted Bibliography Preview ({docPreview.bibliographyEntries.length} References)
            </h3>
            <div className="webapp-paper-preview">
              {docPreview.bibliographyEntries.map((segs, idx) => (
                <p key={idx} className="webapp-bib-entry">
                  {renderRichSegments(segs)}
                </p>
              ))}
            </div>
          </div>
        )}
      </section>

      {lastConvertResult && (
        <section className="webapp-card" aria-labelledby={`${uid}-audit-title`}>
          <div className="webapp-header-row">
            <h2 id={`${uid}-audit-title`} className="webapp-section-title">
              Preservation &amp; Audit Summary
            </h2>
            <span
              className={`webapp-badge ${
                lastConvertResult.preservation.passed ? 'webapp-badge-ok' : 'webapp-badge-danger'
              }`}
            >
              {lastConvertResult.preservation.passed ? (
                <>
                  <CheckCircleIcon size={12} />
                  <span>Preservation Passed</span>
                </>
              ) : (
                <>
                  <XCircleIcon size={12} />
                  <span>Preservation Issue</span>
                </>
              )}
            </span>
          </div>

          <div className="webapp-chip-row">
            <span className="webapp-badge webapp-badge-info">{lastConvertResult.managedLabel}</span>
            <span className="webapp-badge webapp-badge-ok">
              <CheckIcon size={11} />
              <span>Converted {lastConvertResult.auditReport.totalConverted}</span>
            </span>
            <span className="webapp-badge webapp-badge-info">
              <ShieldCheckIcon size={12} />
              <span>{lastConvertResult.preservation.byteIdenticalParts.length} parts byte-identical</span>
            </span>
          </div>

          {lastConvertResult.fallbackReason && (
            <div className="webapp-banner webapp-banner-warn">
              <strong>Fallback Reason:</strong> {lastConvertResult.fallbackReason}
            </div>
          )}

          <div className="webapp-btn-row">
            <button
              type="button"
              className="webapp-btn webapp-btn-primary"
              onClick={handleDownloadDocx}
            >
              <DownloadIcon size={15} />
              <span>Download Reconciled .docx</span>
            </button>
            <button type="button" className="webapp-btn" onClick={handleDownloadCsv}>
              Export Audit CSV
            </button>
            <button type="button" className="webapp-btn" onClick={handleDownloadJson}>
              Export Audit JSON
            </button>
          </div>

          <p className="webapp-muted">
            <strong>Source SHA-256:</strong>{' '}
            <code className="webapp-mono">{lastConvertResult.sourceSha256}</code>
            <br />
            <strong>Output SHA-256:</strong>{' '}
            <code className="webapp-mono">
              {lastStyleResult?.outputSha256 ?? lastConvertResult.outputSha256}
            </code>
          </p>

          <div className="webapp-grid-two">
            <div
              tabIndex={0}
              role="region"
              aria-labelledby={`${uid}-pres-cap`}
              className="webapp-table-wrapper"
            >
              <table
                className="webapp-table webapp-table-stacked"
                style={
                  {
                    '--label-2': '"Before"',
                    '--label-3': '"After"',
                  } as React.CSSProperties
                }
              >
                <caption id={`${uid}-pres-cap`}>OOXML structural preservation counts</caption>
                <thead>
                  <tr>
                    <th scope="col">OOXML Element</th>
                    <th scope="col">Before</th>
                    <th scope="col">After</th>
                  </tr>
                </thead>
                <tbody>
                  {(
                    [
                      ['Tables', 'tables'],
                      ['Equations', 'equations'],
                      ['Drawings', 'drawings'],
                      ['Comments', 'commentRanges'],
                      ['Tracked insertions', 'trackedInsertions'],
                      ['Tracked deletions', 'trackedDeletions'],
                      ['Footnotes', 'footnoteRefs'],
                      ['Smart citations', 'smartCitationSdts'],
                    ] as const
                  ).map(([label, key]) => (
                    <tr key={key}>
                      <th scope="row">{label}</th>
                      <td>{lastConvertResult.preservation.countsBefore[key]}</td>
                      <td>{lastConvertResult.preservation.countsAfter[key]}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>

            <div
              tabIndex={0}
              role="region"
              aria-labelledby={`${uid}-diff-cap`}
              className="webapp-table-wrapper"
            >
              <table
                className="webapp-table webapp-table-stacked"
                style={
                  {
                    '--label-2': '"Converted Text"',
                    '--label-3': '"Action / DOI"',
                  } as React.CSSProperties
                }
              >
                <caption id={`${uid}-diff-cap`}>Per-citation reconciliation audit log</caption>
                <thead>
                  <tr>
                    <th scope="col">Original Span</th>
                    <th scope="col">Initial Render</th>
                    <th scope="col">Action / DOI</th>
                  </tr>
                </thead>
                <tbody>
                  {lastConvertResult.auditReport.entries.map((entry) => (
                    <tr key={entry.occurrenceId}>
                      <th scope="row">
                        P{entry.paragraphIndex + 1}: {entry.rawText}
                      </th>
                      <td>{entry.renderedText || '—'}</td>
                      <td>
                        <span
                          className={`webapp-badge ${
                            entry.action === 'converted' ? 'webapp-badge-ok' : 'webapp-badge-warn'
                          }`}
                        >
                          {entry.action}
                        </span>
                        {entry.dois.filter(Boolean).length > 0 && (
                          <div className="webapp-muted" style={{ marginTop: '0.15rem' }}>
                            {entry.dois.filter(Boolean).join(', ')}
                          </div>
                        )}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        </section>
      )}
    </div>
  );
}
