import JSZip from 'jszip';
import {
  MENDELEY_BIBLIOGRAPHY_TAG,
  MENDELEY_CITATION_TAG_PREFIX,
} from '../schema/index.js';
import { indexDocumentParagraphs, type IndexedParagraph } from './run-mapper.js';
import {
  computeSha256Hex,
  decodeXmlBytes,
  getAttr,
  getDirectChildren,
  getLocalName,
  parseXmlDocument,
  type XmlDocument,
  type XmlElement,
} from './xml-dom.js';

export interface LoadedDocxManuscript {
  sha256: string;
  contentSha256: string;
  originalBytes: Uint8Array;
  zip: JSZip;
  documentXml: XmlDocument;
  paragraphs: IndexedParagraph[];
  existingSmartCitationCount: number;
  hasExistingSmartBibliography: boolean;
}

/**
 * Compute a deterministic SHA-256 digest over canonical visible paragraph text.
 * Unlike raw `.docx` ZIP archive hashes, this digest is invariant across Office.js
 * `getFileAsync(Compressed)` re-zipping timestamps, `docProps/core.xml` metadata edits,
 * transient `_GoBack` bookmarks, and background `<w:proofErr>` / `w:rsidR` run splits.
 */
export async function computeParagraphContentSha256(
  paragraphs: ReadonlyArray<Pick<IndexedParagraph, 'xmlPart' | 'containerKind' | 'fullText'>>,
): Promise<string> {
  const canonical = paragraphs
    .map((p) => `${p.xmlPart}\t${p.containerKind}\t${p.fullText}`)
    .join('\n');
  return computeSha256Hex(new TextEncoder().encode(canonical));
}

function countSmartSdts(doc: XmlDocument): {
  smartCitations: number;
  hasSmartBibliography: boolean;
} {
  let smartCitations = 0;
  let hasSmartBibliography = false;

  function walk(el: XmlElement): void {
    const local = getLocalName(el);
    if (local === 'sdt') {
      const sdtPr = getDirectChildren(el, 'sdtPr')[0];
      const tagEl = sdtPr ? getDirectChildren(sdtPr, 'tag')[0] : undefined;
      const tagVal = tagEl ? getAttr(tagEl, 'val') : undefined;
      if (tagVal?.startsWith(MENDELEY_CITATION_TAG_PREFIX)) {
        smartCitations += 1;
      } else if (tagVal === MENDELEY_BIBLIOGRAPHY_TAG) {
        hasSmartBibliography = true;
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
  return { smartCitations, hasSmartBibliography };
}

/**
 * Load a `.docx` manuscript entirely in memory (browser / WebView2 safe),
 * compute its SHA-256 checksum, parse `word/document.xml`, and build paragraph run maps.
 */
export async function loadDocxManuscript(bytes: Uint8Array): Promise<LoadedDocxManuscript> {
  const originalBytes = new Uint8Array(bytes);
  const [sha256, zip] = await Promise.all([
    computeSha256Hex(originalBytes),
    JSZip.loadAsync(originalBytes),
  ]);

  const docEntry = zip.file('word/document.xml');
  if (!docEntry) {
    throw new Error('Invalid DOCX package: missing word/document.xml.');
  }

  const docBytes = await docEntry.async('uint8array');
  const { text } = decodeXmlBytes(docBytes);
  const documentXml = parseXmlDocument(text);
  const paragraphs = indexDocumentParagraphs(documentXml, 'word/document.xml');
  const contentSha256 = await computeParagraphContentSha256(paragraphs);
  const { smartCitations, hasSmartBibliography } = countSmartSdts(documentXml);

  return {
    sha256,
    contentSha256,
    originalBytes,
    zip,
    documentXml,
    paragraphs,
    existingSmartCitationCount: smartCitations,
    hasExistingSmartBibliography: hasSmartBibliography,
  };
}
