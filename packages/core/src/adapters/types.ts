import type JSZip from 'jszip';
import type { RichTextSegment } from '../csl/index.js';
import { getDirectChildren, type XmlDocument, type XmlElement } from '../docx/index.js';
import {
  decodeUtf8Base64,
  encodeUtf8Base64,
  type CanonicalReference,
  type CslItemData,
  type MendeleyCiteStyleDescriptor,
} from '../schema/index.js';

export const WORD_MAIN_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
export const MCR_STANDALONE_CITATION_TAG_PREFIX = 'MCR_CSL_CITATION_v2_';
export const MCR_STANDALONE_BIBLIOGRAPHY_TAG = 'MCR_CSL_BIBLIOGRAPHY';

export type CitationAdapterMode = 'mendeley-cite' | 'csl-standalone';

export interface McrStandaloneCitationItem {
  id: string;
  itemData: CslItemData;
  locator?: string;
  label?: string;
  prefix?: string;
  suffix?: string;
  'suppress-author'?: boolean;
  composite?: boolean;
}

export interface McrStandaloneTagPayload {
  citationID: string;
  mode: 'parenthetical' | 'narrative' | 'suppress-author' | 'embedded-parenthetical';
  styleId: string;
  citeprocText: string;
  citationItems: McrStandaloneCitationItem[];
}

export function encodeMcrStandaloneCitationTag(payload: McrStandaloneTagPayload): string {
  return `${MCR_STANDALONE_CITATION_TAG_PREFIX}${encodeUtf8Base64(JSON.stringify(payload))}`;
}

export function decodeMcrStandaloneCitationTag(tagValue: string): McrStandaloneTagPayload | null {
  if (!tagValue.startsWith(MCR_STANDALONE_CITATION_TAG_PREFIX)) {
    return null;
  }
  const encoded = tagValue.slice(MCR_STANDALONE_CITATION_TAG_PREFIX.length).trim();
  if (!encoded) return null;
  try {
    const parsed: unknown = JSON.parse(decodeUtf8Base64(encoded));
    if (
      typeof parsed !== 'object' ||
      parsed === null ||
      typeof (parsed as McrStandaloneTagPayload).citationID !== 'string' ||
      !Array.isArray((parsed as McrStandaloneTagPayload).citationItems)
    ) {
      return null;
    }
    return parsed as McrStandaloneTagPayload;
  } catch {
    return null;
  }
}

export interface ResolvedCitationItem {
  reference: CanonicalReference;
  locator?: string;
  locatorLabel?: string;
  prefix?: string;
  suffix?: string;
  suppressAuthor?: boolean;
  composite?: boolean;
}

export interface ResolvedCitationOccurrence {
  citationId: string;
  sdtId: number;
  mode: 'parenthetical' | 'narrative' | 'suppress-author' | 'embedded-parenthetical';
  items: ResolvedCitationItem[];
  rawCiteprocText: string;
  displaySegments: RichTextSegment[];
  styleId: string;
}

export interface AdapterEligibility {
  ok: boolean;
  missingUuidKeys: string[];
}

export interface AdapterFinalizeContext {
  style: MendeleyCiteStyleDescriptor;
  locale: string;
  allCitationEntries: unknown[];
  updatedTimestampMs: number;
}

export interface CreatedCitationSdt {
  sdtElement: XmlElement;
  metadataEntry: unknown;
}

export interface CitationAdapter {
  readonly mode: CitationAdapterMode;
  readonly managedLabel: string;
  canWriteNatively(occurrences: ResolvedCitationOccurrence[]): AdapterEligibility;
  createCitationSdt(
    doc: XmlDocument,
    occurrence: ResolvedCitationOccurrence,
    templateRPr: XmlElement | null,
  ): CreatedCitationSdt;
  createBibliographySdt(
    doc: XmlDocument,
    entries: RichTextSegment[][],
    sdtId: number,
    templateRPr?: XmlElement | null,
  ): XmlElement;
  finalizePackage?(zip: JSZip, context: AdapterFinalizeContext): Promise<void>;
}

/**
 * Create a Word OOXML element in the main `w:` namespace.
 */
export function createWordEl(doc: XmlDocument, localName: string): XmlElement {
  return doc.createElementNS(WORD_MAIN_NS, `w:${localName}`);
}

function removeDirectWordChildren(parent: XmlElement, localNames: ReadonlyArray<string>): void {
  for (const name of localNames) {
    for (const child of getDirectChildren(parent, name)) {
      parent.removeChild(child);
    }
  }
}

/**
 * Remove CSL-controlled character formatting flags (`i`, `b`, `vertAlign`) from a `<w:sdtPr>`
 * `<w:rPr>` element so Word does not force stale superscript/italic/bold onto newly switched styles.
 */
export function clearCslCharacterFlagsFromSdtPr(sdtPr: XmlElement): void {
  const sdtRPr = getDirectChildren(sdtPr, 'rPr')[0];
  if (!sdtRPr) return;
  removeDirectWordChildren(sdtRPr, ['i', 'iCs', 'b', 'bCs', 'vertAlign']);
}

/**
 * Build `<w:r>` runs from RichTextSegments while cloning `<w:rPr>` formatting properties
 * (font family, size, color) and strictly resetting italics, bold, and superscript per segment
 * so switching from superscript styles (Vancouver-AMA, Nature) back to baseline styles (IEEE, APA,
 * Harvard, Vancouver) never leaves sticky superscript formatting behind.
 */
export function buildFormattedRuns(
  doc: XmlDocument,
  segments: RichTextSegment[],
  templateRPr: XmlElement | null,
): XmlElement[] {
  const runs: XmlElement[] = [];

  for (const seg of segments) {
    if (!seg.text) continue;
    // Split on tabs so literal '\t' becomes `<w:tab/>`
    const parts = seg.text.split(/(\t|\n)/);
    for (const part of parts) {
      if (!part) continue;
      const rEl = createWordEl(doc, 'r');

      const rPr = templateRPr
        ? (templateRPr.cloneNode(true) as XmlElement)
        : createWordEl(doc, 'rPr');

      // Strip any stale character style flags inherited from previous CSL style runs
      removeDirectWordChildren(rPr, ['i', 'iCs', 'b', 'bCs', 'vertAlign']);

      if (seg.italic) {
        rPr.appendChild(createWordEl(doc, 'i'));
        rPr.appendChild(createWordEl(doc, 'iCs'));
      }
      if (seg.bold) {
        rPr.appendChild(createWordEl(doc, 'b'));
        rPr.appendChild(createWordEl(doc, 'bCs'));
      }
      if (seg.superscript) {
        const va = createWordEl(doc, 'vertAlign');
        va.setAttribute('w:val', 'superscript');
        rPr.appendChild(va);
      }

      if (rPr.childNodes.length > 0) {
        rEl.appendChild(rPr);
      }

      if (part === '\t') {
        rEl.appendChild(createWordEl(doc, 'tab'));
      } else if (part === '\n') {
        rEl.appendChild(createWordEl(doc, 'br'));
      } else {
        const tEl = createWordEl(doc, 't');
        tEl.textContent = part;
        if (/^\s|\s$/.test(part)) {
          tEl.setAttribute('xml:space', 'preserve');
        }
        rEl.appendChild(tEl);
      }

      runs.push(rEl);
    }
  }

  return runs;
}

/**
 * Build a hanging-indent bibliography `<w:p>` paragraph element from RichTextSegments,
 * preserving the manuscript's base font family, size, and color when `templateRPr` is provided.
 *
 * - Author-date styles (APA, Harvard, Chicago, MLA, etc.) default to a 0.5 in (720 twips) hanging indent.
 * - Numbered flush styles containing a leading tab (`1.\t...`, `[1]\t...`) default to a 0.33 in (480 twips)
 *   hanging indent with a matching left tab stop so wrapped lines align cleanly under the author text.
 * - Every entry includes 6 pt (120 twips) spacing after and left alignment so references never collapse
 *   into an unbroken block.
 */
export function buildBibliographyParagraph(
  doc: XmlDocument,
  segments: RichTextSegment[],
  hangingTwips?: number,
  templateRPr: XmlElement | null = null,
  spaceAfterTwips = 120,
): XmlElement {
  const hasTab = segments.some((s) => s.text.includes('\t'));
  const resolvedHanging = hangingTwips ?? (hasTab ? 480 : 720);

  const pEl = createWordEl(doc, 'p');
  const pPr = createWordEl(doc, 'pPr');

  if (hasTab) {
    const tabs = createWordEl(doc, 'tabs');
    const tab = createWordEl(doc, 'tab');
    tab.setAttribute('w:val', 'left');
    tab.setAttribute('w:pos', String(resolvedHanging));
    tabs.appendChild(tab);
    pPr.appendChild(tabs);
  }

  const spacing = createWordEl(doc, 'spacing');
  spacing.setAttribute('w:before', '0');
  spacing.setAttribute('w:after', String(spaceAfterTwips));
  pPr.appendChild(spacing);

  const ind = createWordEl(doc, 'ind');
  ind.setAttribute('w:left', String(resolvedHanging));
  ind.setAttribute('w:hanging', String(resolvedHanging));
  pPr.appendChild(ind);

  const jc = createWordEl(doc, 'jc');
  jc.setAttribute('w:val', 'left');
  pPr.appendChild(jc);

  pEl.appendChild(pPr);

  for (const run of buildFormattedRuns(doc, segments, templateRPr)) {
    pEl.appendChild(run);
  }
  return pEl;
}
