import { useId, useRef, useState } from 'react';
import {
  CheckCircleIcon,
  DownloadIcon,
  FileWordIcon,
  ShieldCheckIcon,
  UploadIcon,
} from '@mcr/ui';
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
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const [isDragActive, setIsDragActive] = useState(false);
  const [validationError, setValidationError] = useState<string | null>(null);

  const validateAndSelect = (file: File) => {
    if (!file.name.toLowerCase().endsWith('.docx')) {
      setValidationError(
        `Unsupported file "${file.name}". Please select a Microsoft Word OpenXML (.docx) document.`,
      );
      return;
    }
    setValidationError(null);
    onSelectDocxFile(file);
  };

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
      validateAndSelect(file);
    }
  };

  const handleFileChange = (event: React.ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0];
    if (file) {
      validateAndSelect(file);
    }
    event.target.value = '';
  };

  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: '1rem' }}>
      <section className="webapp-card" aria-labelledby={`${uid}-upload-title`}>
        <div className="webapp-header-row">
          <div>
            <h2 id={`${uid}-upload-title`} className="webapp-section-title">
              Manuscript (.docx)
            </h2>
            <p className="webapp-muted">
              Select a Word manuscript containing plain-text author-date citations such as{' '}
              <code>(Smith et al., 2020)</code> or <code>Smith et al. (2020)</code>.
            </p>
          </div>
        </div>

        {validationError && (
          <div className="webapp-banner webapp-banner-danger" role="alert">
            {validationError}
          </div>
        )}

        <div
          className={`webapp-dropzone${isDragActive ? ' webapp-dropzone-active' : ''}`}
          onDragOver={handleDragOver}
          onDragLeave={handleDragLeave}
          onDrop={handleDrop}
        >
          <span className="webapp-dropzone-icon">
            <FileWordIcon size={24} />
          </span>

          <div>
            <strong style={{ display: 'block', fontSize: '0.94rem' }}>
              {isLoading ? 'Reading and indexing manuscript…' : 'Drop your Word manuscript here'}
            </strong>
            <span className="webapp-muted">
              Supported format: Microsoft Word OpenXML (<code>.docx</code>)
            </span>
          </div>

          <label htmlFor={`${uid}-docx-input`} className="visually-hidden">
            Drag and drop a .docx manuscript here, or choose a file
          </label>
          <input
            ref={fileInputRef}
            id={`${uid}-docx-input`}
            className="visually-hidden"
            type="file"
            accept=".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            disabled={isLoading}
            onChange={handleFileChange}
          />

          <div className="webapp-btn-row" style={{ justifyContent: 'center' }}>
            <button
              type="button"
              className="webapp-btn webapp-btn-primary"
              disabled={isLoading}
              onClick={() => fileInputRef.current?.click()}
            >
              <UploadIcon size={15} />
              <span>{isLoading ? 'Processing…' : 'Select .docx Manuscript'}</span>
            </button>
            <button
              type="button"
              className="webapp-btn"
              disabled={isLoading}
              onClick={() => {
                setValidationError(null);
                onLoadDemo();
              }}
            >
              Load Demo Manuscript &amp; Library
            </button>
          </div>
        </div>

        <div className="webapp-support-note">
          <ShieldCheckIcon size={16} style={{ marginTop: '0.12rem', color: 'var(--mcr-ok-accent)' }} />
          <div>
            <strong>Privacy &amp; Document Integrity:</strong> Your manuscript is parsed entirely in
            browser memory and never uploaded to a server. Tables, equations, footnotes, comments,
            tracked changes, and existing smart fields are verified against a SHA-256 source
            snapshot.
          </div>
        </div>
      </section>

      {session && (
        <section className="webapp-card" aria-labelledby={`${uid}-snapshot-title`}>
          <div className="webapp-header-row">
            <div>
              <h2 id={`${uid}-snapshot-title`} className="webapp-section-title">
                Immutable Source Snapshot
              </h2>
              <p className="webapp-muted">
                <strong>{session.fileName}</strong> · {(session.byteLength / 1024).toFixed(1)} kB
              </p>
            </div>
            <span className="webapp-badge webapp-badge-ok">
              <CheckCircleIcon size={13} />
              <span>Indexed Locally</span>
            </span>
          </div>

          <div className="webapp-metrics">
            <div className="webapp-metric">
              <span className="webapp-metric-value">
                {(session.byteLength / 1024).toFixed(1)} kB
              </span>
              <span className="webapp-metric-label">File size</span>
            </div>
            <div className="webapp-metric">
              <span className="webapp-metric-value">{session.extraction.totalParagraphs}</span>
              <span className="webapp-metric-label">Paragraphs</span>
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
              <span className="webapp-metric-label">Existing smart fields</span>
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
              <DownloadIcon size={14} />
              <span>Download Original .docx</span>
            </button>
          </div>
        </section>
      )}
    </div>
  );
}
