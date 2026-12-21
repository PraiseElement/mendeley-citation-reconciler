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
  ChevronDownIcon,
  DownloadIcon,
  ExternalLinkIcon,
  RefreshIcon,
  ShieldCheckIcon,
  XCircleIcon,
} from '@mcr/ui';

export interface ConvertAndStylePanelProps {
  approvedCount: number;
  skippedCount: number;
  activeStyleId: string;
  lastConvertResult: ApplyReconciledCitationsResult | null;
  lastStyleResult: SwitchStyleResult | null;
  staleError: string | null;
  isBusy: boolean;
  documentName: string;
  onConvert: () => void;
  onRescan: () => void;
  onSwitchStyle: (targetStyleId: string) => void;
}

function triggerDownload(blob: Blob, fileName: string): void {
  if (typeof URL === 'undefined' || typeof URL.createObjectURL !== 'function') return;
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 500);
}

interface TaskPaneDocPreview {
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

async function extractDocPreview(docxBytes: Uint8Array): Promise<TaskPaneDocPreview> {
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
        for (const p of getDirectChildren(sdtContent, 'p')) {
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

function renderSegments(segments: RichTextSegment[]) {
  return segments.map((seg, idx) => {
    let node: React.ReactNode = seg.text;
    if (seg.italic) node = <em key={`i-${idx}`}>{node}</em>;
    if (seg.bold) node = <strong key={`b-${idx}`}>{node}</strong>;
    if (seg.superscript) node = <sup key={`s-${idx}`}>{node}</sup>;
    return <span key={idx}>{node}</span>;
  });
}

export function ConvertAndStylePanel({
  approvedCount,
  skippedCount,
  activeStyleId,
  lastConvertResult,
  lastStyleResult,
  staleError,
  isBusy,
  documentName,
  onConvert,
  onRescan,
  onSwitchStyle,
}: ConvertAndStylePanelProps) {
  const uid = useId();
  const styles = useMemo(() => listSupportedCslStyles(), []);
  const [preview, setPreview] = useState<TaskPaneDocPreview>({
    citations: [],
    bibliographyEntries: [],
  });

  const activeBytes = lastStyleResult?.updatedBytes ?? lastConvertResult?.reconciledBytes ?? null;
  const baseName = documentName.replace(/\.docx$/i, '') || 'manuscript';

  useEffect(() => {
    if (!activeBytes) {
      setPreview({ citations: [], bibliographyEntries: [] });
      return;
    }
    let cancelled = false;
    void extractDocPreview(activeBytes).then((res) => {
      if (!cancelled) setPreview(res);
    });
    return () => {
      cancelled = true;
    };
  }, [activeBytes]);

  const handleDownloadDocx = () => {
    if (!activeBytes) return;
    const copy = new Uint8Array(activeBytes);
    triggerDownload(
      new Blob([copy], {
        type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      }),
      `${baseName}-reconciled.docx`,
    );
  };

  const handleDownloadCsv = () => {
    if (!lastConvertResult) return;
    const csv = exportAuditReportCsv(lastConvertResult.auditReport);
    triggerDownload(new Blob([csv], { type: 'text/csv;charset=utf-8' }), `${baseName}-audit.csv`);
  };

  const handleDownloadJson = () => {
    if (!lastConvertResult) return;
    const json = exportAuditReportJson(lastConvertResult.auditReport);
    triggerDownload(
      new Blob([json], { type: 'application/json;charset=utf-8' }),
      `${baseName}-audit.json`,
    );
  };

  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: '0.68rem' }}>
      {staleError && (
        <div className="mcr-banner mcr-banner-danger" role="alert">
          <strong>Document Changed Since Last Scan:</strong> {staleError}
          <div className="mcr-btn-row" style={{ marginTop: '0.45rem' }}>
            <button type="button" className="mcr-btn mcr-btn-sm mcr-btn-primary" onClick={onRescan}>
              <RefreshIcon size={12} />
              <span>Rescan Document</span>
            </button>
          </div>
        </div>
      )}

      <section className="mcr-card" aria-labelledby={`${uid}-convert-heading`}>
        <h2 id={`${uid}-convert-heading`} className="mcr-section-title">
          Convert Approved Citations
        </h2>
        <p className="mcr-muted">
          Verifies the SHA-256 document snapshot before inserting smart citation Content Controls into{' '}
          <strong>{documentName}</strong>.
        </p>
        <div className="mcr-metrics">
          <div className="mcr-metric">
            <span className="mcr-metric-value">{approvedCount}</span>
            <span className="mcr-metric-label">
              <CheckIcon size={11} style={{ color: 'var(--mcr-ok-accent)' }} />
              <span>To Convert</span>
            </span>
          </div>
          <div className="mcr-metric">
            <span className="mcr-metric-value">{skippedCount}</span>
            <span className="mcr-metric-label">Skipped</span>
          </div>
        </div>
        <div className="mcr-btn-row">
          <button
            type="button"
            className="mcr-btn mcr-btn-primary"
            style={{ width: '100%' }}
            disabled={isBusy || approvedCount === 0 || Boolean(lastConvertResult)}
            onClick={onConvert}
          >
            {isBusy
              ? 'Working…'
              : lastConvertResult
                ? `Converted ${lastConvertResult.auditReport.totalConverted} Citations`
                : `Convert ${approvedCount} Citations`}
          </button>
        </div>
      </section>

      <section className="mcr-card" aria-labelledby={`${uid}-style-heading`}>
        <h2 id={`${uid}-style-heading`} className="mcr-section-title">
          Citation Style ({styles.length} Formats)
        </h2>
        <p className="mcr-muted">
          Switch inserted smart citations and bibliography across {styles.length} supported CSL 1.0.2
          academic styles.
        </p>

        <div className="mcr-field">
          <label htmlFor={`${uid}-quick-style-select`}>Quick style selector</label>
          <select
            id={`${uid}-quick-style-select`}
            className="mcr-select"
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

        <div style={{ display: 'flex', flexDirection: 'column', gap: '0.45rem' }}>
          <div>
            <span
              className="mcr-muted"
              style={{
                display: 'block',
                fontSize: '0.68rem',
                fontWeight: 700,
                textTransform: 'uppercase',
                letterSpacing: '0.04em',
                marginBottom: '0.24rem',
              }}
            >
              Author-Date &amp; Humanities
            </span>
            <div className="mcr-btn-row">
              {styles
                .filter((s) => s.descriptor.format === 'author-date')
                .map((style) => (
                  <button
                    key={style.key}
                    type="button"
                    className={`mcr-btn mcr-btn-sm ${
                      activeStyleId === style.key ? 'mcr-btn-primary' : ''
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
              className="mcr-muted"
              style={{
                display: 'block',
                fontSize: '0.68rem',
                fontWeight: 700,
                textTransform: 'uppercase',
                letterSpacing: '0.04em',
                marginBottom: '0.24rem',
              }}
            >
              Numbered &amp; Medical / STEM
            </span>
            <div className="mcr-btn-row">
              {styles
                .filter((s) => s.descriptor.format === 'numeric')
                .map((style) => (
                  <button
                    key={style.key}
                    type="button"
                    className={`mcr-btn mcr-btn-sm ${
                      activeStyleId === style.key ? 'mcr-btn-primary' : ''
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
          <p className="mcr-muted">
            Switched to <strong>{lastStyleResult.styleId}</strong> · Updated{' '}
            {lastStyleResult.updatedCitationCount} citations
            {lastStyleResult.updatedBibliography ? ' and bibliography' : ''}.
          </p>
        )}

        <div
          style={{
            padding: '0.55rem 0.65rem',
            borderRadius: 'var(--mcr-radius-sm)',
            background: 'var(--mcr-surface-subtle)',
            border: '1px solid var(--mcr-border)',
            display: 'flex',
            flexDirection: 'column',
            gap: '0.38rem',
          }}
        >
          <strong style={{ fontSize: '0.76rem' }}>
            Need another journal format? Continue in Mendeley Cite
          </strong>
          <p className="mcr-muted" style={{ margin: 0 }}>
            {lastConvertResult?.adapterMode === 'csl-standalone'
              ? 'To switch into 8,000+ custom journal styles inside Mendeley Cite, connect your Mendeley API library in the Library tab and convert in Native Mendeley Cite (v3) mode, then open References -> Mendeley Cite -> Citation Settings in Word.'
              : 'For 8,000+ additional journal styles, open References -> Mendeley Cite -> Citation Settings -> Change citation style in Word (works natively when converted with a Mendeley API library).'}
          </p>
          <div className="mcr-btn-row">
            <a
              href="https://appsource.microsoft.com/en-us/product/office/WA104382081"
              target="_blank"
              rel="noopener noreferrer"
              className="mcr-btn mcr-btn-sm"
              style={{ textDecoration: 'none' }}
            >
              <span>Get Mendeley Cite Add-in</span>
              <ExternalLinkIcon size={11} />
            </a>
            <a
              href="https://www.mendeley.com/reference-management/mendeley-cite"
              target="_blank"
              rel="noopener noreferrer"
              className="mcr-btn mcr-btn-sm"
              style={{ textDecoration: 'none' }}
            >
              <span>Mendeley Cite Guide</span>
              <ExternalLinkIcon size={11} />
            </a>
          </div>
        </div>

        {preview.citations.length > 0 && (
          <div>
            <h3 className="mcr-card-title" style={{ marginBottom: '0.28rem' }}>
              In-Text Citations ({activeStyleId})
            </h3>
            <div className="mcr-chip-row">
              {preview.citations.map((c, idx) => (
                <span key={`${idx}-${c}`} className="mcr-badge mcr-badge-info">
                  {c}
                </span>
              ))}
            </div>
          </div>
        )}

        {preview.bibliographyEntries.length > 0 && (
          <div>
            <h3 className="mcr-card-title" style={{ marginBottom: '0.28rem' }}>
              Formatted Bibliography ({preview.bibliographyEntries.length})
            </h3>
            <div className="mcr-paper-preview">
              {preview.bibliographyEntries.map((segs, idx) => (
                <p key={idx} className="mcr-bib-entry">
                  {renderSegments(segs)}
                </p>
              ))}
            </div>
          </div>
        )}
      </section>

      {lastConvertResult && (
        <section className="mcr-card" aria-labelledby={`${uid}-audit-heading`}>
          <div className="mcr-header-row">
            <h2 id={`${uid}-audit-heading`} className="mcr-section-title">
              Preservation &amp; Audit Report
            </h2>
            <span
              className={`mcr-badge ${
                lastConvertResult.preservation.passed ? 'mcr-badge-success' : 'mcr-badge-danger'
              }`}
            >
              {lastConvertResult.preservation.passed ? (
                <>
                  <CheckCircleIcon size={11} />
                  <span>Preservation Passed</span>
                </>
              ) : (
                <>
                  <XCircleIcon size={11} />
                  <span>Preservation Issue</span>
                </>
              )}
            </span>
          </div>

          <div className="mcr-chip-row">
            <span className="mcr-badge mcr-badge-info">{lastConvertResult.managedLabel}</span>
            <span className="mcr-badge mcr-badge-success">
              <CheckIcon size={10} />
              <span>Converted {lastConvertResult.auditReport.totalConverted}</span>
            </span>
            <span className="mcr-badge mcr-badge-info">
              <ShieldCheckIcon size={11} />
              <span>{lastConvertResult.preservation.byteIdenticalParts.length} parts identical</span>
            </span>
          </div>

          {lastConvertResult.fallbackReason && (
            <div className="mcr-banner mcr-banner-warn">
              <strong>Fallback used:</strong> {lastConvertResult.fallbackReason}
            </div>
          )}

          {lastConvertResult.preservation.discrepancies.length > 0 && (
            <ul className="mcr-list">
              {lastConvertResult.preservation.discrepancies.map((d) => (
                <li key={d} className="mcr-banner mcr-banner-danger">
                  {d}
                </li>
              ))}
            </ul>
          )}

          <details className="mcr-ui-disclosure">
            <summary>
              <span>OOXML Structural Verification Counts</span>
              <ChevronDownIcon size={12} className="mcr-ui-disclosure-chevron" />
            </summary>
            <div className="mcr-ui-disclosure-body" style={{ padding: 0 }}>
              <div className="mcr-table-wrap" style={{ border: 0, borderRadius: 0 }}>
                <table className="mcr-table">
                  <thead>
                    <tr>
                      <th>OOXML Element</th>
                      <th>Before</th>
                      <th>After</th>
                    </tr>
                  </thead>
                  <tbody>
                    {(
                      [
                        ['Tables', 'tables'],
                        ['Equations', 'equations'],
                        ['Drawings', 'drawings'],
                        ['Comments', 'commentRanges'],
                        ['Tracked ins.', 'trackedInsertions'],
                        ['Tracked del.', 'trackedDeletions'],
                        ['Footnotes', 'footnoteRefs'],
                        ['Smart citations', 'smartCitationSdts'],
                      ] as const
                    ).map(([label, key]) => (
                      <tr key={key}>
                        <td>{label}</td>
                        <td>{lastConvertResult.preservation.countsBefore[key]}</td>
                        <td>{lastConvertResult.preservation.countsAfter[key]}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          </details>

          <div className="mcr-btn-row">
            <button type="button" className="mcr-btn mcr-btn-primary" onClick={handleDownloadDocx}>
              <DownloadIcon size={13} />
              <span>Download Reconciled .docx</span>
            </button>
            <button type="button" className="mcr-btn mcr-btn-sm" onClick={handleDownloadCsv}>
              Export Audit CSV
            </button>
            <button type="button" className="mcr-btn mcr-btn-sm" onClick={handleDownloadJson}>
              Export Audit JSON
            </button>
          </div>
        </section>
      )}
    </div>
  );
}
