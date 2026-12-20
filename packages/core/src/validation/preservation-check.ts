import JSZip from 'jszip';
import {
  decodeXmlBytes,
  getAttr,
  getLocalName,
  parseXmlDocument,
  type XmlDocument,
  type XmlElement,
} from '../docx/index.js';
import {
  MENDELEY_BIBLIOGRAPHY_TAG,
  MENDELEY_CITATION_TAG_PREFIX,
} from '../schema/index.js';
import {
  MCR_STANDALONE_BIBLIOGRAPHY_TAG,
  MCR_STANDALONE_CITATION_TAG_PREFIX,
} from '../adapters/index.js';

export interface DocumentElementCounts {
  tables: number;
  tableRows: number;
  tableCells: number;
  equations: number;
  drawings: number;
  commentRanges: number;
  bookmarks: number;
  trackedInsertions: number;
  trackedDeletions: number;
  footnoteRefs: number;
  endnoteRefs: number;
  wordFields: number;
  smartCitationSdts: number;
  smartBibliographySdts: number;
}

export interface PreservationCheckReport {
  passed: boolean;
  xmlWellFormed: boolean;
  countsBefore: DocumentElementCounts;
  countsAfter: DocumentElementCounts;
  byteIdenticalParts: string[];
  discrepancies: string[];
}

function countElements(doc: XmlDocument): DocumentElementCounts {
  const counts: DocumentElementCounts = {
    tables: 0,
    tableRows: 0,
    tableCells: 0,
    equations: 0,
    drawings: 0,
    commentRanges: 0,
    bookmarks: 0,
    trackedInsertions: 0,
    trackedDeletions: 0,
    footnoteRefs: 0,
    endnoteRefs: 0,
    wordFields: 0,
    smartCitationSdts: 0,
    smartBibliographySdts: 0,
  };

  function walk(el: XmlElement): void {
    const local = getLocalName(el);
    switch (local) {
      case 'tbl':
        counts.tables += 1;
        break;
      case 'tr':
        counts.tableRows += 1;
        break;
      case 'tc':
        counts.tableCells += 1;
        break;
      case 'oMath':
        counts.equations += 1;
        break;
      case 'drawing':
      case 'pict':
        counts.drawings += 1;
        break;
      case 'commentRangeStart':
      case 'commentRangeEnd':
        counts.commentRanges += 1;
        break;
      case 'bookmarkStart':
      case 'bookmarkEnd':
        counts.bookmarks += 1;
        break;
      case 'ins':
        counts.trackedInsertions += 1;
        break;
      case 'del':
        counts.trackedDeletions += 1;
        break;
      case 'footnoteReference':
        counts.footnoteRefs += 1;
        break;
      case 'endnoteReference':
        counts.endnoteRefs += 1;
        break;
      case 'fldSimple':
        counts.wordFields += 1;
        break;
      case 'fldChar':
        if (getAttr(el, 'fldCharType') === 'begin') {
          counts.wordFields += 1;
        }
        break;
      case 'sdt': {
        for (let i = 0; i < el.childNodes.length; i += 1) {
          const child = el.childNodes.item(i);
          if (child && child.nodeType === 1 && getLocalName(child) === 'sdtPr') {
            const sdtPr = child as XmlElement;
            for (let j = 0; j < sdtPr.childNodes.length; j += 1) {
              const prChild = sdtPr.childNodes.item(j);
              if (prChild && prChild.nodeType === 1 && getLocalName(prChild) === 'tag') {
                const tag = getAttr(prChild as XmlElement, 'val') ?? '';
                if (
                  tag.startsWith(MENDELEY_CITATION_TAG_PREFIX) ||
                  tag.startsWith(MCR_STANDALONE_CITATION_TAG_PREFIX)
                ) {
                  counts.smartCitationSdts += 1;
                } else if (
                  tag === MENDELEY_BIBLIOGRAPHY_TAG ||
                  tag === MCR_STANDALONE_BIBLIOGRAPHY_TAG
                ) {
                  counts.smartBibliographySdts += 1;
                }
              }
            }
          }
        }
        break;
      }
      default:
        break;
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
  return counts;
}

function isProtectedNonDocumentPart(path: string): boolean {
  const lower = path.toLowerCase();
  return (
    lower.startsWith('word/media/') ||
    lower === 'word/footnotes.xml' ||
    lower === 'word/endnotes.xml' ||
    lower === 'word/comments.xml' ||
    lower === 'word/styles.xml'
  );
}

/**
 * Verify OOXML structural integrity and zero unintended loss of tables, equations,
 * drawings, comments, bookmarks, tracked changes, footnotes, fields, and binary media.
 */
export async function verifyDocxPreservation(
  originalBytes: Uint8Array,
  reconciledBytes: Uint8Array,
  options: {
    expectedNewCitationSdtCount: number;
  },
): Promise<PreservationCheckReport> {
  const [origZip, recZip] = await Promise.all([
    JSZip.loadAsync(originalBytes),
    JSZip.loadAsync(reconciledBytes),
  ]);

  const discrepancies: string[] = [];
  let xmlWellFormed = true;

  // 1. Validate every XML / .rels part inside the output ZIP is well-formed
  const recEntries = Object.keys(recZip.files)
    .filter((name) => !recZip.files[name]?.dir)
    .sort();

  for (const name of recEntries) {
    const lower = name.toLowerCase();
    if (lower.endsWith('.xml') || lower.endsWith('.rels')) {
      try {
        const bytes = await recZip.file(name)!.async('uint8array');
        parseXmlDocument(decodeXmlBytes(bytes).text);
      } catch (err) {
        xmlWellFormed = false;
        const msg = err instanceof Error ? err.message : String(err);
        discrepancies.push(`Malformed XML in "${name}": ${msg}`);
      }
    }
  }

  // 2. Compare protected binary/secondary parts byte-for-byte
  const byteIdenticalParts: string[] = [];
  const origEntries = Object.keys(origZip.files)
    .filter((name) => !origZip.files[name]?.dir)
    .sort();

  for (const name of origEntries) {
    if (!isProtectedNonDocumentPart(name)) continue;
    const recFile = recZip.file(name);
    if (!recFile) {
      discrepancies.push(`Protected part missing in reconciled DOCX: "${name}"`);
      continue;
    }
    const [b1, b2] = await Promise.all([
      origZip.file(name)!.async('uint8array'),
      recFile.async('uint8array'),
    ]);
    let same = b1.byteLength === b2.byteLength;
    if (same) {
      for (let i = 0; i < b1.byteLength; i += 1) {
        if (b1[i] !== b2[i]) {
          same = false;
          break;
        }
      }
    }
    if (!same) {
      discrepancies.push(`Protected part modified unexpectedly: "${name}"`);
    } else {
      byteIdenticalParts.push(name);
    }
  }

  // 3. Compare word/document.xml structural element counts
  const origDocXml = parseXmlDocument(
    decodeXmlBytes(await origZip.file('word/document.xml')!.async('uint8array')).text,
  );
  const recDocXml = parseXmlDocument(
    decodeXmlBytes(await recZip.file('word/document.xml')!.async('uint8array')).text,
  );

  const countsBefore = countElements(origDocXml);
  const countsAfter = countElements(recDocXml);

  const invariantKeys: Array<keyof DocumentElementCounts> = [
    'tables',
    'tableRows',
    'tableCells',
    'equations',
    'drawings',
    'commentRanges',
    'bookmarks',
    'trackedInsertions',
    'trackedDeletions',
    'footnoteRefs',
    'endnoteRefs',
    'wordFields',
  ];

  for (const key of invariantKeys) {
    if (countsBefore[key] !== countsAfter[key]) {
      discrepancies.push(
        `Element count mismatch for "${key}": before=${countsBefore[key]}, after=${countsAfter[key]}`,
      );
    }
  }

  const expectedTotalSmartCitations =
    countsBefore.smartCitationSdts + options.expectedNewCitationSdtCount;
  if (countsAfter.smartCitationSdts !== expectedTotalSmartCitations) {
    discrepancies.push(
      `Smart citation SDT count mismatch: expected=${expectedTotalSmartCitations}, after=${countsAfter.smartCitationSdts}`,
    );
  }

  return {
    passed: xmlWellFormed && discrepancies.length === 0,
    xmlWellFormed,
    countsBefore,
    countsAfter,
    byteIdenticalParts,
    discrepancies,
  };
}
