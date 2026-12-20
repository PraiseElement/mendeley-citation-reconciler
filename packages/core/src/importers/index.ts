import type { CanonicalReference } from '../schema/index.js';
import { parseBibtex } from './bibtex.js';
import { parseRis } from './ris.js';

export { decodeLatexText, parseBibtex } from './bibtex.js';
export { parseRis } from './ris.js';

/**
 * Detect whether a plain-text reference export is RIS or BibTeX.
 */
export function detectReferenceFormat(content: string): 'ris' | 'bibtex' {
  const cleaned = content.replace(/^\uFEFF/, '').trimStart();
  if (/^TY  -/m.test(cleaned)) {
    return 'ris';
  }
  if (/^@[a-zA-Z]+\s*[{(]/m.test(cleaned)) {
    return 'bibtex';
  }
  return cleaned.includes('ER  -') ? 'ris' : 'bibtex';
}

/**
 * Parse an offline RIS or BibTeX text file into normalized CSL-JSON CanonicalReference records.
 */
export function importReferencesFromText(
  content: string,
  format: 'ris' | 'bibtex' | 'auto' = 'auto',
): CanonicalReference[] {
  const resolved = format === 'auto' ? detectReferenceFormat(content) : format;
  return resolved === 'ris' ? parseRis(content) : parseBibtex(content);
}
