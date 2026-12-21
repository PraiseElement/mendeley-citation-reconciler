import JSZip from 'jszip';
import {
  applyReconciledCitationsToDocx,
  decodeMcrStandaloneCitationTag,
  decodeMendeleyCitationTag,
  decodeXmlBytes,
  extractCitationsFromDocx,
  getAttr,
  getDirectChildren,
  getLocalName,
  loadDocxManuscript,
  MCR_STANDALONE_BIBLIOGRAPHY_TAG,
  MCR_STANDALONE_CITATION_TAG_PREFIX,
  MENDELEY_BIBLIOGRAPHY_TAG,
  MENDELEY_CITATION_TAG_PREFIX,
  parseCiteprocHtmlToSegments,
  parseXmlDocument,
  StaleDocumentChecksumError,
  switchDocxCitationStyle,
  type ApplyReconciledCitationsResult,
  type ApprovedCitationDecision,
  type BibliographyHandlingOption,
  type CitationAdapterMode,
  type ExtractedCitationOccurrence,
  type RichTextSegment,
  type SwitchStyleResult,
  type XmlElement,
  type XmlNode,
} from '@mcr/core';

export interface LocateResult {
  found: boolean;
  message: string;
}

export interface ConvertCitationsParams {
  expectedSourceSha256: string;
  decisions: ApprovedCitationDecision[];
  skippedOccurrences: ExtractedCitationOccurrence[];
  styleId: string;
  locale: string;
  adapterMode: CitationAdapterMode | 'auto';
  bibliographyOption: BibliographyHandlingOption;
}

export interface WordHostAdapter {
  readonly hostMode: 'word' | 'preview';
  readonly hostLabel: string;
  detectWordHost(): Promise<boolean>;
  readActiveDocumentBytes(): Promise<Uint8Array>;
  getDocumentName(): string;
  loadPreviewDocument?(bytes: Uint8Array, fileName?: string): void;
  locateCitationInWord(rawText: string, paragraphIndex: number): Promise<LocateResult>;
  convertCitations(params: ConvertCitationsParams): Promise<ApplyReconciledCitationsResult>;
  switchCitationStyle(targetStyleId: string, locale: string): Promise<SwitchStyleResult>;
}

function escapeHtml(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

interface WordFontSnapshot {
  name?: string;
  size?: number;
  color?: string;
}

function readWordFontSnapshot(
  primary?: { name?: unknown; size?: unknown; color?: unknown } | null,
  fallback?: WordFontSnapshot | null,
): WordFontSnapshot {
  const name =
    typeof primary?.name === 'string' && primary.name.trim().length > 0
      ? primary.name.trim()
      : fallback?.name;
  const size =
    typeof primary?.size === 'number' && Number.isFinite(primary.size) && primary.size > 0
      ? primary.size
      : fallback?.size;
  const color =
    typeof primary?.color === 'string' && primary.color.trim().length > 0
      ? primary.color.trim()
      : fallback?.color;
  return { name, size, color };
}

/**
 * Wrap HTML inserted via Word's `insertHtml(..., replace)` with explicit inline CSS
 * matching the surrounding Word range/paragraph font so Word never resets converted
 * citations to its default HTML font (e.g. Calibri / Aptos 10pt instead of Times New Roman 12pt).
 */
export function wrapHtmlWithWordFont(innerHtml: string, font?: WordFontSnapshot): string {
  if (!font) return innerHtml;
  const rules: string[] = [];
  if (font.name) {
    const escapedFont = font.name.replace(/"/g, "'");
    rules.push(`font-family: "${escapedFont}"`);
  }
  if (typeof font.size === 'number' && Number.isFinite(font.size) && font.size > 0) {
    rules.push(`font-size: ${font.size}pt`);
  }
  if (font.color) {
    rules.push(`color: ${font.color}`);
  }
  if (rules.length === 0) return innerHtml;
  return `<span style="${rules.join('; ')}">${innerHtml}</span>`;
}

function applyWordFontToControl(
  cc: {
    font?: {
      name?: string;
      size?: number;
      color?: string;
      superscript?: boolean;
      subscript?: boolean;
    };
  },
  font: WordFontSnapshot,
  hasSuperscript: boolean,
): void {
  if (!cc.font) return;
  if (font.name) {
    cc.font.name = font.name;
  }
  if (typeof font.size === 'number' && Number.isFinite(font.size) && font.size > 0) {
    cc.font.size = font.size;
  }
  if (font.color) {
    cc.font.color = font.color;
  }
  if (!hasSuperscript) {
    cc.font.superscript = false;
    cc.font.subscript = false;
  }
}

export function segmentsToHtml(segments: RichTextSegment[]): string {
  return segments
    .map((seg) => {
      let html = escapeHtml(seg.text).replace(/\n/g, '<br/>').replace(/\t/g, '&#9;');
      if (seg.italic) html = `<i>${html}</i>`;
      if (seg.bold) html = `<b>${html}</b>`;
      if (seg.superscript) html = `<sup>${html}</sup>`;
      return html;
    })
    .join('');
}

function extractCitationIdFromTag(tagValue: string): string | null {
  if (tagValue.startsWith(MENDELEY_CITATION_TAG_PREFIX)) {
    return decodeMendeleyCitationTag(tagValue)?.citationID ?? null;
  }
  if (tagValue.startsWith(MCR_STANDALONE_CITATION_TAG_PREFIX)) {
    return decodeMcrStandaloneCitationTag(tagValue)?.citationID ?? null;
  }
  return null;
}

interface ParsedBibliographyEntry {
  html: string;
  plainText: string;
  hangingTwips: number;
  hasTab: boolean;
}

interface ParsedSmartSdtSummary {
  tag: string;
  citationId: string | null;
  kind: 'citation' | 'bibliography';
  html: string;
  plainText: string;
  hasSuperscript: boolean;
  isStandalone: boolean;
  bibliographyEntries?: ParsedBibliographyEntry[];
}

function buildFontStyleRules(font?: WordFontSnapshot): string[] {
  if (!font) return [];
  const rules: string[] = [];
  if (font.name) {
    const escapedFont = font.name.replace(/"/g, "'");
    rules.push(`font-family: "${escapedFont}"`);
  }
  if (typeof font.size === 'number' && Number.isFinite(font.size) && font.size > 0) {
    rules.push(`font-size: ${font.size}pt`);
  }
  if (font.color) {
    rules.push(`color: ${font.color}`);
  }
  return rules;
}

/**
 * Build genuine multi-paragraph HTML with explicit Word hanging-indent CSS for
 * bibliography Content Controls so Word renders each reference as its own
 * hanging-indented paragraph (matching Mendeley Cite) instead of a `<br/>` block.
 */
export function buildWordBibliographyHtml(
  summary: Pick<ParsedSmartSdtSummary, 'html' | 'bibliographyEntries'>,
  font?: WordFontSnapshot,
): string {
  const fontRules = buildFontStyleRules(font);
  const entries = summary.bibliographyEntries;
  if (entries && entries.length > 0) {
    return entries
      .map((entry) => {
        const indentPt = Math.round((entry.hangingTwips / 20) * 10) / 10;
        const pRules = [
          'margin-top: 0pt',
          'margin-right: 0pt',
          'margin-bottom: 6pt',
          `margin-left: ${indentPt}pt`,
          `text-indent: -${indentPt}pt`,
          'text-align: left',
          'mso-para-margin-top: 0pt',
          'mso-para-margin-bottom: 6.0pt',
          ...fontRules,
        ];
        return `<p style="${pRules.join('; ')}">${entry.html}</p>`;
      })
      .join('');
  }

  // Fallback if entries were not individually parsed: split on newlines into `<p>` blocks
  const lines = summary.html
    .split(/\n+/)
    .map((line) => line.trim())
    .filter(Boolean);
  if (lines.length === 0) return wrapHtmlWithWordFont(summary.html, font);
  return lines
    .map((line) => {
      const pRules = [
        'margin-top: 0pt',
        'margin-right: 0pt',
        'margin-bottom: 6pt',
        'margin-left: 36pt',
        'text-indent: -36pt',
        'text-align: left',
        'mso-para-margin-top: 0pt',
        'mso-para-margin-bottom: 6.0pt',
        ...fontRules,
      ];
      return `<p style="${pRules.join('; ')}">${line}</p>`;
    })
    .join('');
}

async function applyBibliographyParagraphFormatting(
  context: Word.RequestContext,
  cc: Word.ContentControl,
  font: WordFontSnapshot,
  hangingPoints: number,
  spaceAfterPoints = 6,
): Promise<void> {
  applyWordFontToControl(cc, font, false);
  const paragraphsCollection = (
    cc as unknown as {
      paragraphs?: {
        load?: (props: string) => void;
        items?: Array<{
          leftIndent?: number;
          firstLineIndent?: number;
          spaceBefore?: number;
          spaceAfter?: number;
          alignment?: unknown;
          font?: { name?: string; size?: number; color?: string };
        }>;
      };
    }
  ).paragraphs;
  if (!paragraphsCollection?.load) return;

  paragraphsCollection.load('items');
  await context.sync();

  const leftAlign =
    (typeof Word !== 'undefined' &&
      (Word as unknown as { Alignment?: { left?: unknown } }).Alignment?.left) ||
    'Left';

  for (const p of paragraphsCollection.items ?? []) {
    p.leftIndent = hangingPoints;
    p.firstLineIndent = -hangingPoints;
    p.spaceBefore = 0;
    p.spaceAfter = spaceAfterPoints;
    p.alignment = leftAlign;
    if (p.font) {
      if (font.name) p.font.name = font.name;
      if (typeof font.size === 'number' && Number.isFinite(font.size) && font.size > 0) {
        p.font.size = font.size;
      }
      if (font.color) p.font.color = font.color;
    }
  }
}

function extractBibliographyEntries(sdtContent: XmlElement): ParsedBibliographyEntry[] {
  const entries: ParsedBibliographyEntry[] = [];
  for (const pEl of getDirectChildren(sdtContent, 'p')) {
    const { html, plainText } = extractSdtRichHtml(pEl);
    if (!plainText.trim()) continue;
    const hasTab = plainText.includes('\t');
    const pPr = getDirectChildren(pEl, 'pPr')[0];
    const ind = pPr ? getDirectChildren(pPr, 'ind')[0] : undefined;
    const rawHanging = ind ? Number.parseInt(getAttr(ind, 'hanging') ?? '', 10) : Number.NaN;
    const hangingTwips =
      Number.isFinite(rawHanging) && rawHanging > 0 ? rawHanging : hasTab ? 480 : 720;
    const htmlWithWordTabs = html.replace(
      /&#9;/g,
      '<span style="mso-tab-count:1">&#9;</span>',
    );
    entries.push({
      html: htmlWithWordTabs,
      plainText,
      hangingTwips,
      hasTab,
    });
  }
  return entries;
}

function extractSdtRichHtml(sdtContent: XmlElement): {
  html: string;
  plainText: string;
  hasSuperscript: boolean;
} {
  const segments: RichTextSegment[] = [];

  function walkRuns(node: XmlNode): void {
    if (node.nodeType !== 1) return;
    const el = node as XmlElement;
    const local = getLocalName(el);
    if (local === 'r') {
      const rPr = getDirectChildren(el, 'rPr')[0];
      const italic = rPr ? getDirectChildren(rPr, 'i').length > 0 : false;
      const bold = rPr ? getDirectChildren(rPr, 'b').length > 0 : false;
      const vertAlign = rPr ? getDirectChildren(rPr, 'vertAlign')[0] : undefined;
      const superscript = vertAlign ? getAttr(vertAlign, 'val') === 'superscript' : false;
      for (let i = 0; i < el.childNodes.length; i += 1) {
        const child = el.childNodes.item(i);
        if (!child || child.nodeType !== 1) continue;
        const cLocal = getLocalName(child);
        if (cLocal === 't') {
          segments.push({ text: child.textContent ?? '', italic, bold, superscript });
        } else if (cLocal === 'tab') {
          segments.push({ text: '\t' });
        } else if (cLocal === 'br') {
          segments.push({ text: '\n' });
        }
      }
      return;
    }
    if (local === 'p') {
      if (segments.length > 0) {
        segments.push({ text: '\n' });
      }
    }
    for (let i = 0; i < el.childNodes.length; i += 1) {
      const child = el.childNodes.item(i);
      if (child) walkRuns(child);
    }
  }

  walkRuns(sdtContent);
  const html = segmentsToHtml(segments);
  const plainText = segments.map((s) => s.text).join('');
  const hasSuperscript = segments.some((s) => Boolean(s.superscript));
  return { html, plainText, hasSuperscript };
}

async function extractSmartSdtsFromDocx(bytes: Uint8Array): Promise<{
  citations: ParsedSmartSdtSummary[];
  bibliography: ParsedSmartSdtSummary | null;
}> {
  const zip = await JSZip.loadAsync(bytes);
  const docEntry = zip.file('word/document.xml');
  if (!docEntry) {
    return { citations: [], bibliography: null };
  }
  const { text } = decodeXmlBytes(await docEntry.async('uint8array'));
  const doc = parseXmlDocument(text);

  const citations: ParsedSmartSdtSummary[] = [];
  let bibliography: ParsedSmartSdtSummary | null = null;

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
        const { html, plainText, hasSuperscript } = extractSdtRichHtml(sdtContent);
        citations.push({
          tag: tagVal,
          citationId: extractCitationIdFromTag(tagVal),
          kind: 'citation',
          html,
          plainText,
          hasSuperscript,
          isStandalone: tagVal.startsWith(MCR_STANDALONE_CITATION_TAG_PREFIX),
        });
        return;
      }

      if (
        sdtContent &&
        (tagVal === MENDELEY_BIBLIOGRAPHY_TAG || tagVal === MCR_STANDALONE_BIBLIOGRAPHY_TAG)
      ) {
        const { html, plainText, hasSuperscript } = extractSdtRichHtml(sdtContent);
        const bibliographyEntries = extractBibliographyEntries(sdtContent);
        bibliography = {
          tag: tagVal,
          citationId: null,
          kind: 'bibliography',
          html,
          plainText,
          hasSuperscript,
          isStandalone: tagVal === MCR_STANDALONE_BIBLIOGRAPHY_TAG,
          bibliographyEntries,
        };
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
  return { citations, bibliography };
}

function concatUint8Arrays(chunks: Uint8Array[]): Uint8Array {
  const totalLength = chunks.reduce((sum, c) => sum + c.byteLength, 0);
  const merged = new Uint8Array(totalLength);
  let offset = 0;
  for (const chunk of chunks) {
    merged.set(chunk, offset);
    offset += chunk.byteLength;
  }
  return merged;
}

function sliceDataToUint8Array(data: unknown): Uint8Array {
  if (data instanceof Uint8Array) return data;
  if (data instanceof ArrayBuffer) return new Uint8Array(data);
  if (Array.isArray(data)) return Uint8Array.from(data as number[]);
  if (typeof data === 'string') {
    const binary = atob(data);
    const out = new Uint8Array(binary.length);
    for (let i = 0; i < binary.length; i += 1) {
      out[i] = binary.charCodeAt(i);
    }
    return out;
  }
  throw new Error('Unsupported Office slice payload type returned by getFileAsync.');
}

function readCompressedDocxViaOfficeJs(): Promise<Uint8Array> {
  return new Promise((resolve, reject) => {
    if (typeof Office === 'undefined' || !Office.context?.document?.getFileAsync) {
      reject(new Error('Office.js document API is unavailable.'));
      return;
    }

    Office.context.document.getFileAsync(
      Office.FileType.Compressed,
      { sliceSize: 65536 },
      (fileResult) => {
        if (fileResult.status !== Office.AsyncResultStatus.Succeeded) {
          reject(new Error(fileResult.error?.message ?? 'Failed to read active Word document.'));
          return;
        }

        const file = fileResult.value;
        const sliceCount = file.sliceCount;
        const chunks: Uint8Array[] = new Array(sliceCount);
        let nextIndex = 0;
        let closed = false;

        const safeClose = (): void => {
          if (closed) return;
          closed = true;
          try {
            file.closeAsync(() => {
              // Handle closed.
            });
          } catch {
            // Ignore close errors.
          }
        };

        const fetchNextSlice = (): void => {
          if (nextIndex >= sliceCount) {
            safeClose();
            resolve(concatUint8Arrays(chunks));
            return;
          }

          const currentIndex = nextIndex;
          nextIndex += 1;
          try {
            file.getSliceAsync(currentIndex, (sliceResult) => {
              if (sliceResult.status !== Office.AsyncResultStatus.Succeeded) {
                safeClose();
                reject(
                  new Error(
                    sliceResult.error?.message ??
                      `Failed to read document slice ${currentIndex + 1} of ${sliceCount}.`,
                  ),
                );
                return;
              }
              try {
                chunks[currentIndex] = sliceDataToUint8Array(sliceResult.value.data);
                fetchNextSlice();
              } catch (err) {
                safeClose();
                reject(err);
              }
            });
          } catch (err) {
            safeClose();
            reject(err);
          }
        };

        fetchNextSlice();
      },
    );
  });
}

function isOfficeWordAvailable(): boolean {
  return (
    typeof Office !== 'undefined' &&
    typeof Word !== 'undefined' &&
    typeof Word.run === 'function' &&
    Boolean(Office.context?.document?.getFileAsync)
  );
}

function safeSearchQuery(rawText: string): string {
  return rawText.trim().slice(0, 200);
}

/**
 * Re-anchor approved citation decisions onto live extracted occurrences when the user
 * edited prose or added/removed paragraphs in Word between scanning and converting.
 */
export function reanchorDecisionsToLiveOccurrences(
  decisions: ReadonlyArray<ApprovedCitationDecision>,
  liveOccurrences: ReadonlyArray<ExtractedCitationOccurrence>,
): {
  decisions: ApprovedCitationDecision[];
  skippedOccurrences: ExtractedCitationOccurrence[];
} {
  const claimedLiveIndices = new Set<number>();
  const matchedByDecisionIdx = new Map<number, ExtractedCitationOccurrence>();

  // Pass 1: exact paragraphIndex + startOffset + rawText + item count
  decisions.forEach((decision, dIdx) => {
    const oldOcc = decision.occurrence;
    for (let lIdx = 0; lIdx < liveOccurrences.length; lIdx += 1) {
      if (claimedLiveIndices.has(lIdx)) continue;
      const liveOcc = liveOccurrences[lIdx]!;
      if (
        liveOcc.paragraphIndex === oldOcc.paragraphIndex &&
        liveOcc.startOffset === oldOcc.startOffset &&
        liveOcc.rawText === oldOcc.rawText &&
        liveOcc.items.length === oldOcc.items.length
      ) {
        claimedLiveIndices.add(lIdx);
        matchedByDecisionIdx.set(dIdx, liveOcc);
        break;
      }
    }
  });

  // Pass 2: same paragraphIndex + exact rawText + item count (nearest startOffset)
  decisions.forEach((decision, dIdx) => {
    if (matchedByDecisionIdx.has(dIdx)) return;
    const oldOcc = decision.occurrence;
    let bestLIdx = -1;
    let bestDistance = Number.POSITIVE_INFINITY;
    for (let lIdx = 0; lIdx < liveOccurrences.length; lIdx += 1) {
      if (claimedLiveIndices.has(lIdx)) continue;
      const liveOcc = liveOccurrences[lIdx]!;
      if (
        liveOcc.paragraphIndex === oldOcc.paragraphIndex &&
        liveOcc.rawText === oldOcc.rawText &&
        liveOcc.items.length === oldOcc.items.length
      ) {
        const dist = Math.abs(liveOcc.startOffset - oldOcc.startOffset);
        if (dist < bestDistance) {
          bestDistance = dist;
          bestLIdx = lIdx;
        }
      }
    }
    if (bestLIdx >= 0) {
      claimedLiveIndices.add(bestLIdx);
      matchedByDecisionIdx.set(dIdx, liveOccurrences[bestLIdx]!);
    }
  });

  // Pass 3: shifted paragraphIndex + matching rawText or dedupGroupKey/mode (nearest paragraph & offset)
  decisions.forEach((decision, dIdx) => {
    if (matchedByDecisionIdx.has(dIdx)) return;
    const oldOcc = decision.occurrence;
    let bestLIdx = -1;
    let bestCost = Number.POSITIVE_INFINITY;
    for (let lIdx = 0; lIdx < liveOccurrences.length; lIdx += 1) {
      if (claimedLiveIndices.has(lIdx)) continue;
      const liveOcc = liveOccurrences[lIdx]!;
      if (liveOcc.items.length !== oldOcc.items.length) continue;
      const exactText = liveOcc.rawText === oldOcc.rawText;
      const sameSignature =
        liveOcc.dedupGroupKey === oldOcc.dedupGroupKey && liveOcc.mode === oldOcc.mode;
      if (!exactText && !sameSignature) continue;

      const cost =
        (exactText ? 0 : 500000) +
        Math.abs(liveOcc.paragraphIndex - oldOcc.paragraphIndex) * 10000 +
        Math.abs(liveOcc.startOffset - oldOcc.startOffset);
      if (cost < bestCost) {
        bestCost = cost;
        bestLIdx = lIdx;
      }
    }
    if (bestLIdx >= 0) {
      claimedLiveIndices.add(bestLIdx);
      matchedByDecisionIdx.set(dIdx, liveOccurrences[bestLIdx]!);
    }
  });

  const reanchoredDecisions: ApprovedCitationDecision[] = [];
  decisions.forEach((decision, dIdx) => {
    const liveOcc = matchedByDecisionIdx.get(dIdx);
    if (liveOcc) {
      reanchoredDecisions.push({
        ...decision,
        occurrence: liveOcc,
      });
    }
  });

  const skippedOccurrences = liveOccurrences.filter((_, idx) => !claimedLiveIndices.has(idx));
  return { decisions: reanchoredDecisions, skippedOccurrences };
}

async function waitForOfficeGlobal(): Promise<boolean> {
  if (typeof Office !== 'undefined' && typeof Office.onReady === 'function') {
    return true;
  }
  const win = globalThis as Record<string, unknown>;
  if (win.__mcrOfficeLoadFailed) {
    return false;
  }
  const ua = typeof navigator !== 'undefined' ? navigator.userAgent : '';
  if (!ua || /jsdom/i.test(ua)) {
    return false;
  }
  for (let i = 0; i < 20; i += 1) {
    await new Promise((resolve) => setTimeout(resolve, 60));
    if (typeof Office !== 'undefined' && typeof Office.onReady === 'function') {
      return true;
    }
    if (win.__mcrOfficeLoadFailed) {
      return false;
    }
  }
  return false;
}

export class OfficeJsWordBridge implements WordHostAdapter {
  readonly hostMode = 'word' as const;
  readonly hostLabel = 'Microsoft Word (Live Office.js)';
  private lastDocumentName = 'Active Word Document.docx';
  private knownScanSnapshots = new Map<string, { rawSha256: string; contentSha256: string }>();

  async detectWordHost(): Promise<boolean> {
    const hasOffice = await waitForOfficeGlobal();
    if (!hasOffice) {
      return false;
    }
    try {
      const info = await Office.onReady();
      if (info?.host === Office.HostType.Word && isOfficeWordAvailable()) {
        const url = Office.context?.document?.url;
        if (url) {
          const parts = url.split(/[\\/]/);
          this.lastDocumentName = parts[parts.length - 1] || this.lastDocumentName;
        }
        return true;
      }
      return false;
    } catch {
      return false;
    }
  }

  getDocumentName(): string {
    return this.lastDocumentName;
  }

  async readActiveDocumentBytes(): Promise<Uint8Array> {
    const bytes = await readCompressedDocxViaOfficeJs();
    try {
      const manuscript = await loadDocxManuscript(bytes);
      const snapshot = {
        rawSha256: manuscript.sha256,
        contentSha256: manuscript.contentSha256,
      };
      this.knownScanSnapshots.set(manuscript.sha256, snapshot);
      this.knownScanSnapshots.set(manuscript.contentSha256, snapshot);
    } catch {
      // Let downstream callers surface invalid DOCX errors naturally.
    }
    return bytes;
  }

  async locateCitationInWord(rawText: string, paragraphIndex: number): Promise<LocateResult> {
    const query = safeSearchQuery(rawText);
    if (!query) {
      return { found: false, message: 'No citation text available to locate.' };
    }

    return Word.run(async (context) => {
      const paragraphs = context.document.body.paragraphs;
      paragraphs.load('items');
      await context.sync();

      const targetParagraph = paragraphs.items[paragraphIndex];
      if (targetParagraph) {
        const hits = targetParagraph.search(query, { matchCase: false });
        hits.load('items');
        await context.sync();
        if (hits.items[0]) {
          hits.items[0].select();
          await context.sync();
          return {
            found: true,
            message: `Selected "${rawText}" in paragraph ${paragraphIndex + 1}.`,
          };
        }
      }

      const fallbackHits = context.document.body.search(query, { matchCase: false });
      fallbackHits.load('items');
      await context.sync();
      if (fallbackHits.items[0]) {
        fallbackHits.items[0].select();
        await context.sync();
        return {
          found: true,
          message: `Selected "${rawText}" in the document body.`,
        };
      }

      return {
        found: false,
        message: `Could not locate "${rawText}" in Word. Try rescanning if the document changed.`,
      };
    });
  }

  async convertCitations(params: ConvertCitationsParams): Promise<ApplyReconciledCitationsResult> {
    const currentBytes = await readCompressedDocxViaOfficeJs();
    const currentManuscript = await loadDocxManuscript(currentBytes);

    let effectiveExpectedHash = params.expectedSourceSha256;
    let effectiveDecisions = params.decisions;
    let effectiveSkipped = params.skippedOccurrences;

    const knownSnapshot = params.expectedSourceSha256
      ? this.knownScanSnapshots.get(params.expectedSourceSha256)
      : undefined;

    if (!params.expectedSourceSha256) {
      effectiveExpectedHash = currentManuscript.contentSha256;
    } else if (
      params.expectedSourceSha256 === currentManuscript.sha256 ||
      params.expectedSourceSha256 === currentManuscript.contentSha256
    ) {
      effectiveExpectedHash = currentManuscript.contentSha256;
    } else if (knownSnapshot) {
      if (knownSnapshot.contentSha256 === currentManuscript.contentSha256) {
        // Office.js getFileAsync re-zipped with new timestamps / metadata / bookmarks, text unchanged
        effectiveExpectedHash = currentManuscript.contentSha256;
      } else {
        // Visible manuscript text changed in Word after scanning — re-anchor onto live occurrences
        const liveExtracted = extractCitationsFromDocx(currentManuscript);
        const reanchored = reanchorDecisionsToLiveOccurrences(
          params.decisions,
          liveExtracted.occurrences,
        );
        if (params.decisions.length > 0 && reanchored.decisions.length === 0) {
          if (currentManuscript.existingSmartCitationCount > 0) {
            throw new Error(
              'These approved citations have already been converted into smart citations in your document. Use Citation Style below to change formats, or click Rescan Document to scan for new plain-text citations.',
            );
          }
          throw new StaleDocumentChecksumError(
            params.expectedSourceSha256,
            currentManuscript.sha256,
          );
        }
        effectiveDecisions = reanchored.decisions;
        effectiveSkipped = reanchored.skippedOccurrences;
        effectiveExpectedHash = currentManuscript.contentSha256;
      }
    }

    const result = await applyReconciledCitationsToDocx({
      originalBytes: currentBytes,
      expectedSourceSha256: effectiveExpectedHash,
      decisions: effectiveDecisions,
      skippedOccurrences: effectiveSkipped,
      styleId: params.styleId,
      locale: params.locale,
      adapterMode: params.adapterMode,
      bibliographyOption: params.bibliographyOption,
    });

    const targetSdts = await extractSmartSdtsFromDocx(result.reconciledBytes);
    const convertedEntries = result.auditReport.entries.filter((e) => e.action === 'converted');

    await Word.run(async (context) => {
      const paragraphs = context.document.body.paragraphs;
      paragraphs.load('items');
      const bodyFontObj = (context.document.body as unknown as { font?: { load?: (p: string) => void } })
        .font;
      bodyFontObj?.load?.('name,size,color');
      const existingControls = context.document.contentControls;
      existingControls.load('items/tag');
      await context.sync();

      let fallbackBodyFont = readWordFontSnapshot(
        (context.document.body as unknown as { font?: { name?: unknown; size?: unknown; color?: unknown } })
          .font,
      );

      const existingTags = new Set(existingControls.items.map((c) => c.tag));
      const newCitationSdts = targetSdts.citations.filter((s) => !existingTags.has(s.tag));

      // Apply right-to-left by paragraphIndex (and startOffset within paragraph) so offsets stay stable.
      const pairs = convertedEntries
        .map((entry, idx) => ({
          entry,
          sdt: newCitationSdts[idx],
          startOffset: effectiveDecisions[idx]?.occurrence.startOffset ?? 0,
        }))
        .filter(
          (
            p,
          ): p is {
            entry: (typeof convertedEntries)[number];
            sdt: ParsedSmartSdtSummary;
            startOffset: number;
          } => Boolean(p.sdt),
        )
        .sort((a, b) =>
          b.entry.paragraphIndex !== a.entry.paragraphIndex
            ? b.entry.paragraphIndex - a.entry.paragraphIndex
            : b.startOffset - a.startOffset,
        );

      const seenInParagraphByQuery = new Map<string, number>();

      for (const { entry, sdt } of pairs) {
        const searchText = safeSearchQuery(entry.rawText);
        if (!searchText) continue;

        const targetPara = paragraphs.items[entry.paragraphIndex];
        let matchedRange: Word.Range | null = null;
        if (targetPara) {
          const hits = targetPara.search(searchText, { matchCase: false });
          hits.load('items');
          await context.sync();
          if (hits.items.length > 0) {
            const seenKey = `${entry.paragraphIndex}::${searchText.toLowerCase()}`;
            const seenCount = seenInParagraphByQuery.get(seenKey) ?? 0;
            seenInParagraphByQuery.set(seenKey, seenCount + 1);
            const pickIndex = Math.max(0, hits.items.length - 1 - seenCount);
            matchedRange = hits.items[pickIndex] ?? hits.items[0] ?? null;
          }
        }
        if (!matchedRange) {
          const docHits = context.document.body.search(searchText, { matchCase: false });
          docHits.load('items');
          await context.sync();
          matchedRange = docHits.items[0] ?? null;
        }
        if (!matchedRange) continue;

        // Read the exact surrounding Word font (family, point size, color) BEFORE replacing
        const rangeFontLoader = (
          matchedRange as unknown as { font?: { load?: (p: string) => void; name?: unknown; size?: unknown; color?: unknown } }
        ).font;
        const paraFontLoader = (
          targetPara as unknown as { font?: { load?: (p: string) => void; name?: unknown; size?: unknown; color?: unknown } } | undefined
        )?.font;
        if (rangeFontLoader?.load || paraFontLoader?.load) {
          rangeFontLoader?.load?.('name,size,color');
          paraFontLoader?.load?.('name,size,color');
          await context.sync();
        }
        const paraFont = readWordFontSnapshot(paraFontLoader, fallbackBodyFont);
        const activeFont = readWordFontSnapshot(rangeFontLoader, paraFont);
        if (activeFont.name && !fallbackBodyFont.name) {
          fallbackBodyFont = activeFont;
        }

        const cc = matchedRange.insertContentControl();
        cc.tag = sdt.tag;
        if (sdt.isStandalone) {
          cc.title = result.managedLabel;
        }
        const rawHtml = sdt.html || escapeHtml(entry.renderedText);
        cc.insertHtml(wrapHtmlWithWordFont(rawHtml, activeFont), Word.InsertLocation.replace);
        applyWordFontToControl(cc, activeFont, sdt.hasSuperscript);
        await context.sync();
      }

      if (targetSdts.bibliography && params.bibliographyOption !== 'none') {
        const bibCc = existingControls.items.find(
          (c) =>
            c.tag === MENDELEY_BIBLIOGRAPHY_TAG || c.tag === MCR_STANDALONE_BIBLIOGRAPHY_TAG,
        );
        const bibHtml = buildWordBibliographyHtml(targetSdts.bibliography, fallbackBodyFont);
        const defaultHangingTwips =
          targetSdts.bibliography.bibliographyEntries?.[0]?.hangingTwips ?? 720;
        const hangingPoints = Math.round((defaultHangingTwips / 20) * 10) / 10;
        if (bibCc) {
          bibCc.tag = targetSdts.bibliography.tag;
          if (targetSdts.bibliography.isStandalone) {
            bibCc.title = result.managedLabel;
          }
          bibCc.insertHtml(bibHtml, Word.InsertLocation.replace);
          await applyBibliographyParagraphFormatting(context, bibCc, fallbackBodyFont, hangingPoints);
          await context.sync();
        } else {
          const endRange = context.document.body.insertParagraph(
            '',
            Word.InsertLocation.end,
          );
          const newBibCc = endRange.insertContentControl();
          newBibCc.tag = targetSdts.bibliography.tag;
          if (targetSdts.bibliography.isStandalone) {
            newBibCc.title = result.managedLabel;
          }
          newBibCc.insertHtml(bibHtml, Word.InsertLocation.replace);
          await applyBibliographyParagraphFormatting(
            context,
            newBibCc,
            fallbackBodyFont,
            hangingPoints,
          );
          await context.sync();
        }
      }
    });

    return result;
  }

  async switchCitationStyle(targetStyleId: string, locale: string): Promise<SwitchStyleResult> {
    const currentBytes = await this.readActiveDocumentBytes();
    const switchResult = await switchDocxCitationStyle(currentBytes, targetStyleId, { locale });
    const updatedSdts = await extractSmartSdtsFromDocx(switchResult.updatedBytes);

    const byCitationId = new Map<string, ParsedSmartSdtSummary>();
    for (const cit of updatedSdts.citations) {
      if (cit.citationId) {
        byCitationId.set(cit.citationId, cit);
      }
    }

    await Word.run(async (context) => {
      const controls = context.document.contentControls;
      controls.load('items/tag');
      const bodyFontObj = (context.document.body as unknown as { font?: { load?: (p: string) => void } })
        .font;
      bodyFontObj?.load?.('name,size,color');
      await context.sync();

      const citationUpdates: Array<{ cc: Word.ContentControl; updated: ParsedSmartSdtSummary }> = [];
      const bibControls: Word.ContentControl[] = [];

      for (const cc of controls.items) {
        const citId = extractCitationIdFromTag(cc.tag);
        if (citId) {
          const updated = byCitationId.get(citId);
          if (updated) {
            citationUpdates.push({ cc, updated });
            // Pass 1: Load each control's current manuscript font (family, size, color) and clear
            // any sticky superscript/subscript/italic/bold BEFORE replacing HTML.
            (cc.font as unknown as { load?: (p: string) => void })?.load?.('name,size,color');
            if (cc.font) {
              cc.font.superscript = false;
              cc.font.subscript = false;
              cc.font.italic = false;
              cc.font.bold = false;
            }
          }
          continue;
        }
        if (
          updatedSdts.bibliography &&
          (cc.tag === MENDELEY_BIBLIOGRAPHY_TAG || cc.tag === MCR_STANDALONE_BIBLIOGRAPHY_TAG)
        ) {
          bibControls.push(cc);
          (cc.font as unknown as { load?: (p: string) => void })?.load?.('name,size,color');
          if (cc.font) {
            cc.font.superscript = false;
            cc.font.subscript = false;
          }
        }
      }
      await context.sync();

      const fallbackBodyFont = readWordFontSnapshot(
        (context.document.body as unknown as { font?: { name?: unknown; size?: unknown; color?: unknown } })
          .font,
      );

      // Pass 2: Insert newly formatted HTML wrapped in the exact manuscript font and re-apply font + baseline
      for (const { cc, updated } of citationUpdates) {
        const savedFont = readWordFontSnapshot(
          cc.font as unknown as { name?: unknown; size?: unknown; color?: unknown },
          fallbackBodyFont,
        );
        cc.tag = updated.tag;
        cc.insertHtml(wrapHtmlWithWordFont(updated.html, savedFont), Word.InsertLocation.replace);
        applyWordFontToControl(cc, savedFont, updated.hasSuperscript);
      }

      if (updatedSdts.bibliography) {
        const defaultHangingTwips =
          updatedSdts.bibliography.bibliographyEntries?.[0]?.hangingTwips ?? 720;
        const hangingPoints = Math.round((defaultHangingTwips / 20) * 10) / 10;
        for (const cc of bibControls) {
          const savedBibFont = readWordFontSnapshot(
            cc.font as unknown as { name?: unknown; size?: unknown; color?: unknown },
            fallbackBodyFont,
          );
          const styledBibHtml = buildWordBibliographyHtml(updatedSdts.bibliography, savedBibFont);
          cc.tag = updatedSdts.bibliography.tag;
          cc.insertHtml(styledBibHtml, Word.InsertLocation.replace);
          await applyBibliographyParagraphFormatting(context, cc, savedBibFont, hangingPoints);
        }
      }
      await context.sync();
    });

    return switchResult;
  }
}

export async function createDefaultPreviewDocx(): Promise<Uint8Array> {
  const zip = new JSZip();
  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>`,
  );
  zip.file(
    '_rels/.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`,
  );
  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:r><w:t>Translational Cancer Genomics Manuscript (Preview)</w:t></w:r></w:p>
    <w:p><w:r><w:t>The hallmarks of cancer framework organizes tumor biology into core capabilities (Hanahan &amp; Weinberg, 2011, p. 648).</w:t></w:r></w:p>
    <w:p><w:r><w:t>Jumper et al. (2021) demonstrated highly accurate protein structure prediction at atomic resolution.</w:t></w:r></w:p>
    <w:p><w:r><w:t>Clinical cohort disparities were reported in urban screening programs (Adeyemi et al., 2021).</w:t></w:r></w:p>
    <w:p><w:r><w:t>Follow-up modeling confirmed the same screening trend (Adeyemi et al., 2021).</w:t></w:r></w:p>
    <w:p><w:r><w:t>Metabolic reprogramming supports rapid proliferation (Vander Heiden et al., 2009).</w:t></w:r></w:p>
    <w:p><w:r><w:t>References</w:t></w:r></w:p>
    <w:p><w:r><w:t>Hanahan, D., &amp; Weinberg, R. A. (2011). Hallmarks of Cancer: The Next Generation. </w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t>Cell</w:t></w:r><w:r><w:t>, 144(5), 646-674. https://doi.org/10.1016/j.cell.2011.02.013</w:t></w:r></w:p>
    <w:p><w:r><w:t>Jumper, J., et al. (2021). Highly accurate protein structure prediction with AlphaFold. </w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t>Nature</w:t></w:r><w:r><w:t>, 596, 583-589. https://doi.org/10.1038/s41586-021-03819-2</w:t></w:r></w:p>
    <w:p><w:r><w:t>Vander Heiden, M. G., Cantley, L. C., &amp; Thompson, C. B. (2009). Understanding the Warburg Effect: The Metabolic Requirements of Cell Proliferation. </w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t>Science</w:t></w:r><w:r><w:t>, 324(5930), 1029-1033. https://doi.org/10.1126/science.1160809</w:t></w:r></w:p>
  </w:body>
</w:document>`,
  );
  return zip.generateAsync({ type: 'uint8array' });
}

export class InMemoryPreviewWordBridge implements WordHostAdapter {
  readonly hostMode = 'preview' as const;
  readonly hostLabel = 'Preview Host (Browser / Test Sandbox)';
  private bytes: Uint8Array | null;
  private fileName: string;
  lastLocated: { rawText: string; paragraphIndex: number } | null = null;

  constructor(initialBytes?: Uint8Array, fileName = 'preview-manuscript.docx') {
    this.bytes = initialBytes ? new Uint8Array(initialBytes) : null;
    this.fileName = fileName;
  }

  async detectWordHost(): Promise<boolean> {
    return false;
  }

  getDocumentName(): string {
    return this.fileName;
  }

  loadPreviewDocument(bytes: Uint8Array, fileName = 'uploaded-manuscript.docx'): void {
    this.bytes = new Uint8Array(bytes);
    this.fileName = fileName;
  }

  async readActiveDocumentBytes(): Promise<Uint8Array> {
    if (!this.bytes) {
      this.bytes = await createDefaultPreviewDocx();
    }
    return new Uint8Array(this.bytes);
  }

  async locateCitationInWord(rawText: string, paragraphIndex: number): Promise<LocateResult> {
    this.lastLocated = { rawText, paragraphIndex };
    return {
      found: true,
      message: `Preview mode: focused "${rawText}" at paragraph ${paragraphIndex + 1}.`,
    };
  }

  async convertCitations(params: ConvertCitationsParams): Promise<ApplyReconciledCitationsResult> {
    const currentBytes = await this.readActiveDocumentBytes();
    const result = await applyReconciledCitationsToDocx({
      originalBytes: currentBytes,
      expectedSourceSha256: params.expectedSourceSha256,
      decisions: params.decisions,
      skippedOccurrences: params.skippedOccurrences,
      styleId: params.styleId,
      locale: params.locale,
      adapterMode: params.adapterMode,
      bibliographyOption: params.bibliographyOption,
    });
    this.bytes = new Uint8Array(result.reconciledBytes);
    return result;
  }

  async switchCitationStyle(targetStyleId: string, locale: string): Promise<SwitchStyleResult> {
    const currentBytes = await this.readActiveDocumentBytes();
    const result = await switchDocxCitationStyle(currentBytes, targetStyleId, { locale });
    this.bytes = new Uint8Array(result.updatedBytes);
    return result;
  }
}

export function previewFormattedHtml(rawHtml: string): RichTextSegment[] {
  return parseCiteprocHtmlToSegments(rawHtml);
}
