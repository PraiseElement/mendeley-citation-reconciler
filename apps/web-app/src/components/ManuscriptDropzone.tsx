import { useId, useState } from 'react';
import type { WebManuscriptSession } from '../state/manuscriptSession.js';

export interface ManuscriptDropzoneProps {
  session: WebManuscriptSession | null;
  isLoading: boolean;
  onSelectDocxFile: (file: File) => void;
  onLoadDemo: () => void;
  onDownloadOriginal: () => void;
  onContinueToLibrary: () => void;
}

export function ManuscriptDropzone({
  session,
  isLoading,
  onSelectDocxFile,
  onLoadDemo,
  onDownloadOriginal,
  onContinueToLibrary,
}: ManuscriptDropzoneProps) {
  const uid = useId();
  const [isDragActive, setIsDragActive] = useState(false);

  const handleDragOver = (event: React.DragEvent<HTMLDivElement>) => {
    event.preventDefault();
    setIsDragActive(true);
  };

  const handleDragLeave = () => {
    setIsDragActive(false);
  };

  const handleDrop = (event: React.DragEvent<HTMLDivElement>) => {
    event.preventDefault();
    setIsDragActive(false);
    const file = event.dataTransfer.files?.[0];
    if (file) {
      onSelectDocxFile(file);
    }
  };

  const handleFileChange = (event: React.ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0];
    if (file) {
      onSelectDocxFile(file);
    }
    event.target.value = '';
  };

  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: '1.1rem' }}>
      <section className="webapp-card webapp-hero-card" aria-labelledby={`${uid}-upload-title`}>
        <svg
          className="webapp-hero-ornament"
          width="148"
          height="148"
          viewBox="0 0 148 148"
          fill="none"
          aria-hidden="true"
        >
          <circle cx="74" cy="74" r="66" stroke="currentColor" strokeWidth="1" strokeDasharray="4 4" />
          <circle cx="74" cy="74" r="46" stroke="currentColor" strokeWidth="1" />
          <ellipse cx="74" cy="74" rx="64" ry="24" transform="rotate(-24 74 74)" stroke="currentColor" strokeWidth="1" />
          <ellipse cx="74" cy="74" rx="64" ry="24" transform="rotate(24 74 74)" stroke="currentColor" strokeWidth="1" />
          <circle cx="74" cy="74" r="4" fill="currentColor" />
          <circle cx="122" cy="52" r="3" fill="currentColor" />
          <circle cx="31" cy="96" r="3" fill="currentColor" />
        </svg>
        <div className="webapp-header-row">
          <div>
            <p className="webapp-eyebrow">Stage I · Archival Manuscript Ingestion</p>
            <h2 id={`${uid}-upload-title`} className="webapp-section-title">
              Upload Manuscript (.docx)
            </h2>
            <p className="webapp-muted">
              Turn plain-text citations like <code>(Smith et al., 2020)</code> into genuine,
              style-switchable smart citations in seconds — 100% locally inside your browser.
            </p>
          </div>
          <div className="webapp-chip-row">
            <span className="webapp-badge webapp-badge-ok">🔒 Zero Manuscript Upload</span>
            <span className="webapp-badge webapp-badge-warn">⚡ Native Mendeley Cite v3</span>
            <span className="webapp-badge webapp-badge-info">🎨 6 Built-in CSL Styles</span>
          </div>
        </div>

        <div
          className={`webapp-dropzone${isDragActive ? ' webapp-dropzone-active' : ''}`}
          onDragOver={handleDragOver}
          onDragLeave={handleDragLeave}
          onDrop={handleDrop}
        >
          <div style={{ display: 'flex', alignItems: 'center', gap: '0.85rem', flexWrap: 'wrap' }}>
            <span className="webapp-brand-mark" aria-hidden="true">
              <svg width="22" height="22" viewBox="0 0 24 24" fill="none">
                <path
                  d="M14 2H7a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2V7l-5-5Z"
                  stroke="currentColor"
                  strokeWidth="1.8"
                  strokeLinejoin="round"
                />
                <path d="M14 2v5h5" stroke="currentColor" strokeWidth="1.8" strokeLinejoin="round" />
                <path
                  d="M9 13h6M9 17h4"
                  stroke="currentColor"
                  strokeWidth="1.8"
                  strokeLinecap="round"
                />
              </svg>
            </span>
            <div style={{ flex: '1 1 16rem' }}>
              <strong style={{ display: 'block', fontSize: '0.96rem' }}>
                Select or Drop Your Word Manuscript (.docx)
              </strong>
              <span className="webapp-muted">
                Tables, equations, footnotes, comments, tracked changes, and existing Mendeley
                fields are preserved byte-safely via SHA-256 verification.
              </span>
            </div>
          </div>

          <div className="webapp-field">
            <label htmlFor={`${uid}-docx-input`}>
              Drag and drop a .docx manuscript here, or choose a file
            </label>
            <input
              id={`${uid}-docx-input`}
              className="webapp-input"
              type="file"
              accept=".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document"
              disabled={isLoading}
              onChange={handleFileChange}
            />
          </div>

          <div className="webapp-btn-row">
            <button
              type="button"
              className="webapp-btn webapp-btn-primary"
              disabled={isLoading}
              onClick={onLoadDemo}
            >
              {isLoading ? 'Loading…' : 'Load Demo Manuscript & Library'}
            </button>
            <span className="webapp-muted">
              Try a complete oncology &amp; docking manuscript with colliding citations in 1 click.
            </span>
          </div>
        </div>

        <div className="webapp-hero-grid">
          <div className="webapp-feature-tile">
            <strong>1. Bibliography Mining</strong>
            <p className="webapp-muted">
              Automatically parses your existing plain-text References section to enrich in-text
              citations with full titles, journals, and DOIs before matching.
            </p>
          </div>
          <div className="webapp-feature-tile">
            <strong>2. Precision Disambiguation</strong>
            <p className="webapp-muted">
              Dynamic renormalized scoring flags same-author/same-year collisions and near-ties
              (&lt;15 pt margin) for human approval rather than guessing silently.
            </p>
          </div>
          <div className="webapp-feature-tile">
            <strong>3. Dual Smart Output</strong>
            <p className="webapp-muted">
              Writes native Mendeley Cite v3 controls when Mendeley UUIDs are connected, or clean
              MCR Standalone CSL controls for offline RIS/BibTeX libraries.
            </p>
          </div>
        </div>
      </section>

      {session && (
        <section className="webapp-card" aria-labelledby={`${uid}-snapshot-title`}>
          <div className="webapp-header-row">
            <h2 id={`${uid}-snapshot-title`} className="webapp-section-title">
              Immutable Source Snapshot
            </h2>
            <span className="webapp-badge webapp-badge-ok">✓ Loaded Locally</span>
          </div>

          <div className="webapp-metrics">
            <div className="webapp-metric">
              <span className="webapp-metric-value">
                {(session.byteLength / 1024).toFixed(1)} kB
              </span>
              <span className="webapp-metric-label">{session.fileName}</span>
            </div>
            <div className="webapp-metric">
              <span className="webapp-metric-value">{session.extraction.totalParagraphs}</span>
              <span className="webapp-metric-label">Paragraphs indexed</span>
            </div>
            <div className="webapp-metric">
              <span className="webapp-metric-value">{session.extraction.occurrences.length}</span>
              <span className="webapp-metric-label">Plain-text citations</span>
            </div>
            <div className="webapp-metric">
              <span className="webapp-metric-value">
                {session.extraction.minedBibliography.length}
              </span>
              <span className="webapp-metric-label">Mined references</span>
            </div>
            <div className="webapp-metric">
              <span className="webapp-metric-value">
                {session.extraction.existingSmartCitationCount}
              </span>
              <span className="webapp-metric-label">Protected smart fields</span>
            </div>
          </div>

          <p className="webapp-muted">
            <strong>Source SHA-256:</strong>{' '}
            <code className="webapp-mono">{session.sha256}</code>
          </p>

          <div className="webapp-btn-row">
            <button
              type="button"
              className="webapp-btn webapp-btn-primary"
              onClick={onContinueToLibrary}
            >
              Continue to Reference Library
            </button>
            <button type="button" className="webapp-btn" onClick={onDownloadOriginal}>
              Download Untouched Original .docx
            </button>
          </div>
        </section>
      )}
    </div>
  );
}
