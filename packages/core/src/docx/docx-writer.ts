import JSZip from 'jszip';
import {
  buildBibliographyParagraph,
  buildFormattedRuns,
  clearCslCharacterFlagsFromSdtPr,
  createWordEl,
  CslStandaloneAdapter,
  decodeMcrStandaloneCitationTag,
  encodeMcrStandaloneCitationTag,
  MCR_STANDALONE_BIBLIOGRAPHY_TAG,
  MCR_STANDALONE_CITATION_TAG_PREFIX,
  MendeleyCiteAdapter,
  type CitationAdapter,
  type CitationAdapterMode,
  type ResolvedCitationItem,
  type ResolvedCitationOccurrence,
} from '../adapters/index.js';
import {
  formatDocumentCitationsAndBibliography,
  getCslStyleDescriptor,
  type FormatClusterInput,
} from '../csl/index.js';
import { mineManuscriptBibliography, type ExtractedCitationOccurrence } from '../extractor/index.js';
import {
  decodeMendeleyCitationTag,
  encodeMendeleyCitationTag,
  MENDELEY_BIBLIOGRAPHY_TAG,
  MENDELEY_CITATION_ID_PREFIX,
  MENDELEY_CITATION_TAG_PREFIX,
  type CanonicalReference,
  type MendeleyCiteWebExtensionEntry,
} from '../schema/index.js';
import {
  buildReconciliationAuditReport,
  verifyDocxPreservation,
  type PreservationCheckReport,
  type ReconciliationAuditEntry,
  type ReconciliationAuditReport,
} from '../validation/index.js';
import { computeParagraphContentSha256 } from './docx-reader.js';
import { indexDocumentParagraphs, isolateCitationRunSpan } from './run-mapper.js';
import {
  computeSha256Hex,
  decodeXmlBytes,
  getAttr,
  getDirectChildren,
  getLocalName,
  parseXmlDocument,
  serializeXmlDocument,
  type XmlDocument,
  type XmlElement,
} from './xml-dom.js';

export class StaleDocumentChecksumError extends Error {
  readonly expectedSha256: string;
  readonly actualSha256: string;

  constructor(expectedSha256: string, actualSha256: string) {
    super(
      `Document checksum mismatch: expected ${expectedSha256.slice(0, 12)}..., got ${actualSha256.slice(0, 12)}... (document was modified; please rescan).`,
    );
    this.name = 'StaleDocumentChecksumError';
    this.expectedSha256 = expectedSha256;
    this.actualSha256 = actualSha256;
  }
}

export interface ApprovedCitationDecision {
  occurrence: ExtractedCitationOccurrence;
  items: ResolvedCitationItem[];
  confidenceScores?: Array<number | null>;
}

export type BibliographyHandlingOption =
  | 'replace-plain-text'
  | 'append-if-missing'
  | 'preserve-plain-text'
  | 'none';

export interface ApplyReconciledCitationsParams {
  originalBytes: Uint8Array;
  expectedSourceSha256?: string;
  decisions: ApprovedCitationDecision[];
  skippedOccurrences?: ExtractedCitationOccurrence[];
  styleId: string;
  locale?: string;
  adapterMode?: CitationAdapterMode | 'auto';
  bibliographyOption?: BibliographyHandlingOption;
}

export interface ApplyReconciledCitationsResult {
  reconciledBytes: Uint8Array;
  outputSha256: string;
  sourceSha256: string;
  adapterMode: CitationAdapterMode;
  managedLabel: string;
  fallbackReason: string | null;
  preservation: PreservationCheckReport;
  auditReport: ReconciliationAuditReport;
}

export interface SwitchStyleResult {
  updatedBytes: Uint8Array;
  outputSha256: string;
  styleId: string;
  updatedCitationCount: number;
  updatedBibliography: boolean;
}

function generateUuidV4(): string {
  if (typeof globalThis.crypto?.randomUUID === 'function') {
    return globalThis.crypto.randomUUID();
  }
  const bytes = new Uint8Array(16);
  globalThis.crypto.getRandomValues(bytes);
  bytes[6] = (bytes[6]! & 0x0f) | 0x40;
  bytes[8] = (bytes[8]! & 0x3f) | 0x80;
  const hex = Array.from(bytes, (b) => b.toString(16).padStart(2, '0')).join('');
  return `${hex.slice(0, 8)}-${hex.slice(8, 12)}-${hex.slice(12, 16)}-${hex.slice(16, 20)}-${hex.slice(20)}`;
}

function generateDeterministicSdtId(seedIndex: number): number {
  return 1_000_000_000 + ((seedIndex * 2654435761) % 900_000_000);
}

interface ExistingSmartSdtRef {
  kind: 'mendeley' | 'mcr-standalone';
  sdtElement: XmlElement;
  sdtPr: XmlElement;
  sdtContent: XmlElement;
  tagElement: XmlElement;
  tagValue: string;
  citationId: string;
  mode: 'parenthetical' | 'narrative' | 'suppress-author' | 'embedded-parenthetical';
  items: FormatClusterInput['items'];
  templateRPr: XmlElement | null;
  mendeleyPayload?: NonNullable<ReturnType<typeof decodeMendeleyCitationTag>>;
  mcrPayload?: NonNullable<ReturnType<typeof decodeMcrStandaloneCitationTag>>;
}

function isSdtEmbeddedInsideParentheses(sdtElement: XmlElement): boolean {
  let parent = sdtElement.parentNode;
  while (parent && parent.nodeType === 1 && getLocalName(parent) !== 'p') {
    parent = parent.parentNode;
  }
  if (!parent || parent.nodeType !== 1) return false;

  let beforeText = '';
  let afterText = '';
  let seenSelf = false;
  for (let i = 0; i < parent.childNodes.length; i += 1) {
    const child = parent.childNodes.item(i);
    if (!child) continue;
    if (child === sdtElement) {
      seenSelf = true;
      continue;
    }
    const t = child.textContent ?? '';
    if (!seenSelf) beforeText += t;
    else afterText += t;
  }

  let openDepth = 0;
  for (let i = 0; i < beforeText.length; i += 1) {
    if (beforeText[i] === '(') openDepth += 1;
    else if (beforeText[i] === ')') openDepth = Math.max(0, openDepth - 1);
  }
  if (openDepth <= 0) return false;

  // Verify a closing ')' appears after the SDT in the same paragraph
  return afterText.includes(')');
}

function collectExistingSmartElements(doc: XmlDocument): {
  citationSdts: ExistingSmartSdtRef[];
  bibliographySdts: XmlElement[];
  paragraphOrderMap: Map<XmlElement, number>;
} {
  const citationSdts: ExistingSmartSdtRef[] = [];
  const bibliographySdts: XmlElement[] = [];
  const paragraphOrderMap = new Map<XmlElement, number>();
  let pCounter = 0;

  function walk(el: XmlElement): void {
    const local = getLocalName(el);
    if (local === 'p' && !paragraphOrderMap.has(el)) {
      paragraphOrderMap.set(el, pCounter);
      pCounter += 1;
    }

    if (local === 'sdt') {
      const sdtPr = getDirectChildren(el, 'sdtPr')[0];
      const sdtContent = getDirectChildren(el, 'sdtContent')[0];
      const tagEl = sdtPr ? getDirectChildren(sdtPr, 'tag')[0] : undefined;
      const tagVal = tagEl ? (getAttr(tagEl, 'val') ?? '') : '';

      if (tagVal === MENDELEY_BIBLIOGRAPHY_TAG || tagVal === MCR_STANDALONE_BIBLIOGRAPHY_TAG) {
        bibliographySdts.push(el);
        return;
      }

      if (sdtPr && sdtContent && tagEl && tagVal.startsWith(MENDELEY_CITATION_TAG_PREFIX)) {
        const decoded = decodeMendeleyCitationTag(tagVal);
        if (decoded) {
          const isComposite =
            decoded.properties.mode === 'composite' ||
            decoded.citationItems.some((c) => Boolean(c.composite));
          const isSuppress =
            !isComposite && decoded.citationItems.some((c) => Boolean(c['suppress-author']));
          const isEmbedded = !isComposite && !isSuppress && isSdtEmbeddedInsideParentheses(el);
          const firstRun = getDirectChildren(sdtContent, 'r')[0];
          const templateRPr = firstRun ? (getDirectChildren(firstRun, 'rPr')[0] ?? null) : null;

          citationSdts.push({
            kind: 'mendeley',
            sdtElement: el,
            sdtPr,
            sdtContent,
            tagElement: tagEl,
            tagValue: tagVal,
            citationId: decoded.citationID,
            mode: isComposite
              ? 'narrative'
              : isSuppress
                ? 'suppress-author'
                : isEmbedded
                  ? 'embedded-parenthetical'
                  : 'parenthetical',
            items: decoded.citationItems.map((ci) => ({
              csl: ci.itemData,
              locator: ci.locator,
              locatorLabel: ci.label,
              prefix: ci.prefix,
              suffix: ci.suffix,
              suppressAuthor: ci['suppress-author'],
              composite: ci.composite,
            })),
            templateRPr,
            mendeleyPayload: decoded,
          });
        }
        return;
      }

      if (sdtPr && sdtContent && tagEl && tagVal.startsWith(MCR_STANDALONE_CITATION_TAG_PREFIX)) {
        const decoded = decodeMcrStandaloneCitationTag(tagVal);
        if (decoded) {
          const firstRun = getDirectChildren(sdtContent, 'r')[0];
          const templateRPr = firstRun ? (getDirectChildren(firstRun, 'rPr')[0] ?? null) : null;
          citationSdts.push({
            kind: 'mcr-standalone',
            sdtElement: el,
            sdtPr,
            sdtContent,
            tagElement: tagEl,
            tagValue: tagVal,
            citationId: decoded.citationID,
            mode: decoded.mode,
            items: decoded.citationItems.map((ci) => ({
              csl: ci.itemData,
              locator: ci.locator,
              locatorLabel: ci.label,
              prefix: ci.prefix,
              suffix: ci.suffix,
              suppressAuthor: ci['suppress-author'],
              composite: ci.composite,
            })),
            templateRPr,
            mcrPayload: decoded,
          });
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
  return { citationSdts, bibliographySdts, paragraphOrderMap };
}

function findEnclosingParagraphIndex(
  node: XmlElement,
  paragraphOrderMap: Map<XmlElement, number>,
): number {
  let curr: XmlElement | null = node;
  while (curr) {
    if (paragraphOrderMap.has(curr)) {
      return paragraphOrderMap.get(curr)!;
    }
    curr = curr.parentNode && curr.parentNode.nodeType === 1 ? (curr.parentNode as XmlElement) : null;
  }
  return 0;
}

function clearElementChildren(el: XmlElement): void {
  while (el.firstChild) {
    el.removeChild(el.firstChild);
  }
}

function extractNarrativeAuthorPrefix(
  rawText: string,
  mode: string,
  items?: FormatClusterInput['items'],
): string | undefined {
  if (mode !== 'narrative') return undefined;
  const trimmed = rawText.trim();
  const bracketIdx = trimmed.search(/[(\[]/);
  if (bracketIdx > 0) {
    return trimmed.slice(0, bracketIdx).trim();
  }
  const strippedTrailingNums = trimmed.replace(/\s+\d+(?:[\s,–\-]+\d+)*$/, '').trim();
  if (
    strippedTrailingNums &&
    strippedTrailingNums !== trimmed &&
    /\p{L}/u.test(strippedTrailingNums)
  ) {
    return strippedTrailingNums;
  }
  const authors = items?.[0]?.csl.author;
  if (authors && authors.length > 0) {
    const first = authors[0]?.family ?? authors[0]?.literal;
    if (first) {
      if (authors.length === 1) return first;
      if (authors.length === 2) {
        const second = authors[1]?.family ?? authors[1]?.literal;
        return second ? `${first} & ${second}` : first;
      }
      return `${first} et al.`;
    }
  }
  return undefined;
}

function toCanonicalStub(csl: FormatClusterInput['items'][number]['csl'], kind: 'mendeley' | 'mcr-standalone'): CanonicalReference {
  return {
    csl,
    mendeley_uuid: kind === 'mendeley' ? csl.id : null,
    doi: csl.DOI?.toLowerCase() ?? null,
    pmid: csl.PMID ?? null,
    source_record_key: csl.id,
    source_kind: kind === 'mendeley' ? 'mendeley-api' : 'bibtex',
  };
}

function findNearestUnclaimedSpan(
  fullText: string,
  rawText: string,
  expectedStart: number,
  claimed: ReadonlyArray<{ start: number; end: number }>,
): { start: number; end: number } | null {
  if (!rawText) return null;
  const overlapsClaimed = (start: number, end: number): boolean =>
    claimed.some((c) => start < c.end && end > c.start);

  const exactEnd = expectedStart + rawText.length;
  if (
    expectedStart >= 0 &&
    exactEnd <= fullText.length &&
    fullText.slice(expectedStart, exactEnd) === rawText &&
    !overlapsClaimed(expectedStart, exactEnd)
  ) {
    return { start: expectedStart, end: exactEnd };
  }

  let best: { start: number; end: number; distance: number } | null = null;
  let searchFrom = 0;
  while (searchFrom <= fullText.length - rawText.length) {
    const idx = fullText.indexOf(rawText, searchFrom);
    if (idx === -1) break;
    const end = idx + rawText.length;
    if (!overlapsClaimed(idx, end)) {
      const distance = Math.abs(idx - expectedStart);
      if (!best || distance < best.distance) {
        best = { start: idx, end, distance };
      }
    }
    searchFrom = idx + 1;
  }

  return best ? { start: best.start, end: best.end } : null;
}

/**
 * Non-destructively apply approved citation reconciliation decisions to a `.docx` buffer,
 * verify OOXML preservation, and return the reconciled `.docx` plus a CSV/JSON audit report.
 */
export async function applyReconciledCitationsToDocx(
  params: ApplyReconciledCitationsParams,
): Promise<ApplyReconciledCitationsResult> {
  const immutableOriginal = new Uint8Array(params.originalBytes);
  const sourceSha256 = await computeSha256Hex(immutableOriginal);

  const zip = await JSZip.loadAsync(immutableOriginal);
  const docEntry = zip.file('word/document.xml');
  if (!docEntry) {
    throw new Error('Invalid DOCX package: missing word/document.xml.');
  }

  const docXmlText = decodeXmlBytes(await docEntry.async('uint8array')).text;
  const docXml = parseXmlDocument(docXmlText);
  const paragraphs = indexDocumentParagraphs(docXml, 'word/document.xml');

  if (params.expectedSourceSha256 && params.expectedSourceSha256 !== sourceSha256) {
    const sourceContentSha256 = await computeParagraphContentSha256(paragraphs);
    if (params.expectedSourceSha256 !== sourceContentSha256) {
      throw new StaleDocumentChecksumError(params.expectedSourceSha256, sourceSha256);
    }
  }

  const bibMining = mineManuscriptBibliography(paragraphs);

  const { citationSdts: existingSmartSdts, bibliographySdts, paragraphOrderMap } =
    collectExistingSmartElements(docXml);

  // Build resolved occurrences for adapter eligibility check
  const preliminaryOccurrences: ResolvedCitationOccurrence[] = params.decisions.map(
    (decision, idx) => ({
      citationId: `${MENDELEY_CITATION_ID_PREFIX}${generateUuidV4()}`,
      sdtId: generateDeterministicSdtId(idx + 1),
      mode: decision.occurrence.mode,
      items: decision.items,
      rawCiteprocText: decision.occurrence.rawText,
      displaySegments: [{ text: decision.occurrence.rawText }],
      styleId: params.styleId,
    }),
  );

  // Select adapter honestly (never fabricate Mendeley UUIDs)
  const requestedMode = params.adapterMode ?? 'auto';
  const mendeleyAdapter = new MendeleyCiteAdapter();
  const standaloneAdapter = new CslStandaloneAdapter();

  let adapter: CitationAdapter;
  let fallbackReason: string | null = null;

  if (requestedMode === 'csl-standalone') {
    adapter = standaloneAdapter;
  } else {
    const eligibility = mendeleyAdapter.canWriteNatively(preliminaryOccurrences);
    if (eligibility.ok) {
      adapter = mendeleyAdapter;
    } else if (requestedMode === 'mendeley-cite') {
      throw new Error(
        `Cannot write native Mendeley Cite citations: missing Mendeley Document UUIDs for ${eligibility.missingUuidKeys.join(', ')}.`,
      );
    } else {
      adapter = standaloneAdapter;
      fallbackReason = `Switched to MCR Standalone CSL because ${eligibility.missingUuidKeys.length} cited reference(s) lack live Mendeley Document UUIDs (${eligibility.missingUuidKeys.slice(0, 3).join(', ')}).`;
    }
  }

  // Merge existing smart SDTs + new approved decisions in forward document order for citeproc
  interface OrderedClusterRef {
    sortParagraph: number;
    sortOffset: number;
    kind: 'existing' | 'new';
    citationId: string;
    clusterInput: FormatClusterInput;
    existingRef?: ExistingSmartSdtRef;
    decisionIdx?: number;
  }

  const orderedClusters: OrderedClusterRef[] = [];

  existingSmartSdts.forEach((existing, idx) => {
    orderedClusters.push({
      sortParagraph: findEnclosingParagraphIndex(existing.sdtElement, paragraphOrderMap),
      sortOffset: idx * 0.001,
      kind: 'existing',
      citationId: existing.citationId,
      clusterInput: {
        citationId: existing.citationId,
        mode: existing.mode,
        items: existing.items,
      },
      existingRef: existing,
    });
  });

  params.decisions.forEach((decision, idx) => {
    const resolved = preliminaryOccurrences[idx]!;
    orderedClusters.push({
      sortParagraph: decision.occurrence.paragraphIndex,
      sortOffset: decision.occurrence.startOffset,
      kind: 'new',
      citationId: resolved.citationId,
      clusterInput: {
        citationId: resolved.citationId,
        mode: decision.occurrence.mode,
        narrativeAuthorPrefix: extractNarrativeAuthorPrefix(
          decision.occurrence.rawText,
          decision.occurrence.mode,
        ),
        items: decision.items.map((item) => ({
          csl: {
            ...item.reference.csl,
            id:
              adapter.mode === 'mendeley-cite' && item.reference.mendeley_uuid
                ? item.reference.mendeley_uuid
                : item.reference.csl.id,
          },
          locator: item.locator,
          locatorLabel: item.locatorLabel,
          prefix: item.prefix,
          suffix: item.suffix,
          suppressAuthor: item.suppressAuthor,
          composite: item.composite,
        })),
      },
      decisionIdx: idx,
    });
  });

  orderedClusters.sort((a, b) =>
    a.sortParagraph !== b.sortParagraph
      ? a.sortParagraph - b.sortParagraph
      : a.sortOffset - b.sortOffset,
  );

  const formatted = formatDocumentCitationsAndBibliography({
    styleId: params.styleId,
    locale: params.locale,
    clusters: orderedClusters.map((c) => c.clusterInput),
  });

  // Update any pre-existing smart citation SDTs in place if re-numbered or restyled
  const allMetadataEntriesByClusterId = new Map<string, unknown>();
  for (const entry of orderedClusters) {
    if (entry.kind !== 'existing' || !entry.existingRef) continue;
    const fmt = formatted.clusters.get(entry.citationId);
    const ref = entry.existingRef;
    if (fmt) {
      clearCslCharacterFlagsFromSdtPr(ref.sdtPr);
      clearElementChildren(ref.sdtContent);
      for (const run of buildFormattedRuns(docXml, fmt.segments, ref.templateRPr)) {
        ref.sdtContent.appendChild(run);
      }
      if (ref.kind === 'mendeley' && ref.mendeleyPayload) {
        ref.mendeleyPayload.manualOverride.citeprocText = fmt.rawCiteprocText;
        const newTag = encodeMendeleyCitationTag(ref.mendeleyPayload);
        ref.tagElement.setAttribute('w:val', newTag);
        const webEntry: MendeleyCiteWebExtensionEntry = {
          citationID: ref.mendeleyPayload.citationID,
          properties: ref.mendeleyPayload.properties,
          isEdited: ref.mendeleyPayload.isEdited,
          manualOverride: ref.mendeleyPayload.manualOverride,
          citationTag: newTag,
          citationItems: ref.mendeleyPayload.citationItems,
        };
        allMetadataEntriesByClusterId.set(entry.citationId, webEntry);
      } else if (ref.kind === 'mcr-standalone' && ref.mcrPayload) {
        ref.mcrPayload.styleId = params.styleId;
        ref.mcrPayload.citeprocText = fmt.rawCiteprocText;
        ref.tagElement.setAttribute('w:val', encodeMcrStandaloneCitationTag(ref.mcrPayload));
        allMetadataEntriesByClusterId.set(entry.citationId, ref.mcrPayload);
      }
    }
  }

  // Group new decisions by paragraphIndex and replace RIGHT-TO-LEFT (descending startOffset)
  const decisionsByParagraph = new Map<number, number[]>();
  params.decisions.forEach((decision, idx) => {
    const list = decisionsByParagraph.get(decision.occurrence.paragraphIndex) ?? [];
    list.push(idx);
    decisionsByParagraph.set(decision.occurrence.paragraphIndex, list);
  });

  const auditEntriesByDecisionIdx = new Map<number, ReconciliationAuditEntry>();

  for (const [pIdx, decisionIndices] of decisionsByParagraph.entries()) {
    const para = paragraphs[pIdx];
    if (!para) {
      throw new Error(`Paragraph index ${pIdx} not found in word/document.xml.`);
    }

    const orderedAsc = [...decisionIndices].sort(
      (a, b) =>
        params.decisions[a]!.occurrence.startOffset -
        params.decisions[b]!.occurrence.startOffset,
    );

    const claimedSpans: Array<{ start: number; end: number }> = [];
    const resolvedSpans = orderedAsc.map((dIdx) => {
      const occ = params.decisions[dIdx]!.occurrence;
      const span = findNearestUnclaimedSpan(
        para.fullText,
        occ.rawText,
        occ.startOffset,
        claimedSpans,
      );
      if (!span) {
        throw new StaleDocumentChecksumError(
          params.expectedSourceSha256 ?? sourceSha256,
          sourceSha256,
        );
      }
      claimedSpans.push(span);
      return { dIdx, start: span.start, end: span.end };
    });

    const sortedDesc = [...resolvedSpans].sort((a, b) => b.start - a.start);

    for (const { dIdx, start, end } of sortedDesc) {
      const decision = params.decisions[dIdx]!;
      const resolved = preliminaryOccurrences[dIdx]!;
      const fmt = formatted.clusters.get(resolved.citationId);
      if (fmt) {
        resolved.rawCiteprocText = fmt.rawCiteprocText;
        resolved.displaySegments = fmt.segments;
      }

      const isolated = isolateCitationRunSpan(
        para.paragraphElement,
        start,
        end,
      );

      const { sdtElement, metadataEntry } = adapter.createCitationSdt(
        docXml,
        resolved,
        isolated.clonedRPr,
      );
      allMetadataEntriesByClusterId.set(resolved.citationId, metadataEntry);

      const firstTarget = isolated.targetRuns[0]!;
      const parent = firstTarget.parentNode;
      if (!parent) {
        throw new Error('Target run parent missing during SDT insertion.');
      }
      parent.insertBefore(sdtElement, firstTarget);
      for (const oldRun of isolated.targetRuns) {
        oldRun.parentNode?.removeChild(oldRun);
      }

      auditEntriesByDecisionIdx.set(dIdx, {
        occurrenceId: decision.occurrence.occurrenceId,
        paragraphIndex: decision.occurrence.paragraphIndex,
        rawText: decision.occurrence.rawText,
        mode: decision.occurrence.mode,
        action: 'converted',
        adapterMode: adapter.mode,
        managedLabel: adapter.managedLabel,
        referenceIds: decision.items.map((i) => i.reference.source_record_key),
        mendeleyUuids: decision.items.map((i) => i.reference.mendeley_uuid),
        dois: decision.items.map((i) => i.reference.doi),
        confidenceScores:
          decision.confidenceScores ?? decision.items.map(() => null),
        renderedText: fmt?.plainText ?? decision.occurrence.rawText,
      });
    }
  }

  // Bibliography handling (preserve manuscript font family, size, and color on bibliography runs)
  const extractFirstParagraphRPr = (pEl?: XmlElement | null): XmlElement | null => {
    if (!pEl) return null;
    const firstRun = getDirectChildren(pEl, 'r')[0];
    const rPr = firstRun ? getDirectChildren(firstRun, 'rPr')[0] : undefined;
    return rPr ? (rPr.cloneNode(true) as XmlElement) : null;
  };

  const sampleBodyRPr =
    paragraphs
      .filter((p) => p.containerKind === 'body' && p.segments.length > 0)
      .map((p) => extractFirstParagraphRPr(p.paragraphElement))
      .find((r) => r !== null) ?? null;

  const bibOption = params.bibliographyOption ?? 'replace-plain-text';
  if (bibOption !== 'none' && formatted.bibliographyEntries.length > 0) {
    if (bibliographySdts.length > 0) {
      // Refresh existing bibliography SDT content
      const bibSdt = bibliographySdts[0]!;
      const bibContent = getDirectChildren(bibSdt, 'sdtContent')[0];
      if (bibContent) {
        const existingBibP = getDirectChildren(bibContent, 'p')[0];
        const bibRPr = extractFirstParagraphRPr(existingBibP) ?? sampleBodyRPr;
        clearElementChildren(bibContent);
        for (const entrySegments of formatted.bibliographyEntries) {
          bibContent.appendChild(buildBibliographyParagraph(docXml, entrySegments, undefined, bibRPr));
        }
      }
    } else if (bibOption === 'replace-plain-text' && bibMining.headingParagraphIndex !== null) {
      const entryIndices = bibMining.protectedParagraphIndices.filter(
        (idx) => idx !== bibMining.headingParagraphIndex,
      );
      if (entryIndices.length > 0) {
        const firstEntryPara = paragraphs[entryIndices[0]!]?.paragraphElement;
        const bibRPr = extractFirstParagraphRPr(firstEntryPara) ?? sampleBodyRPr;
        if (firstEntryPara?.parentNode) {
          const bibSdt = adapter.createBibliographySdt(
            docXml,
            formatted.bibliographyEntries,
            generateDeterministicSdtId(9000),
            bibRPr,
          );
          firstEntryPara.parentNode.insertBefore(bibSdt, firstEntryPara);
          for (const idx of entryIndices) {
            const pEl = paragraphs[idx]?.paragraphElement;
            pEl?.parentNode?.removeChild(pEl);
          }
        }
      }
    } else if (bibOption === 'append-if-missing') {
      const body = getDirectChildren(docXml.documentElement!, 'body')[0] ?? docXml.documentElement!;
      const sectPr = getDirectChildren(body, 'sectPr')[0] ?? null;

      const headingP = createWordEl(docXml, 'p');
      const headingR = createWordEl(docXml, 'r');
      const headingRPr = sampleBodyRPr
        ? (sampleBodyRPr.cloneNode(true) as XmlElement)
        : createWordEl(docXml, 'rPr');
      if (getDirectChildren(headingRPr, 'b').length === 0) {
        headingRPr.appendChild(createWordEl(docXml, 'b'));
      }
      headingR.appendChild(headingRPr);
      const headingT = createWordEl(docXml, 't');
      headingT.textContent = 'References';
      headingR.appendChild(headingT);
      headingP.appendChild(headingR);

      const bibSdt = adapter.createBibliographySdt(
        docXml,
        formatted.bibliographyEntries,
        generateDeterministicSdtId(9000),
        sampleBodyRPr,
      );

      if (sectPr) {
        body.insertBefore(headingP, sectPr);
        body.insertBefore(bibSdt, sectPr);
      } else {
        body.appendChild(headingP);
        body.appendChild(bibSdt);
      }
    }
  }

  zip.file('word/document.xml', serializeXmlDocument(docXml));

  // Finalize adapter-specific package parts (e.g., Mendeley Cite webextension1.xml)
  const orderedMetadataEntries = orderedClusters
    .map((c) => allMetadataEntriesByClusterId.get(c.citationId))
    .filter((x) => x !== undefined);

  if (adapter.finalizePackage) {
    await adapter.finalizePackage(zip, {
      style: formatted.styleDescriptor,
      locale: formatted.locale,
      allCitationEntries: orderedMetadataEntries,
      updatedTimestampMs: Date.now(),
    });
  }

  const reconciledBytes = await zip.generateAsync({ type: 'uint8array' });
  const outputSha256 = await computeSha256Hex(reconciledBytes);

  const preservation = await verifyDocxPreservation(immutableOriginal, reconciledBytes, {
    expectedNewCitationSdtCount: params.decisions.length,
  });

  const auditEntries: ReconciliationAuditEntry[] = [];
  for (let i = 0; i < params.decisions.length; i += 1) {
    const entry = auditEntriesByDecisionIdx.get(i);
    if (entry) auditEntries.push(entry);
  }
  for (const skipped of params.skippedOccurrences ?? []) {
    auditEntries.push({
      occurrenceId: skipped.occurrenceId,
      paragraphIndex: skipped.paragraphIndex,
      rawText: skipped.rawText,
      mode: skipped.mode,
      action: 'skipped',
      adapterMode: adapter.mode,
      managedLabel: adapter.managedLabel,
      referenceIds: [],
      mendeleyUuids: [],
      dois: [],
      confidenceScores: [],
      renderedText: skipped.rawText,
    });
  }

  const auditReport = buildReconciliationAuditReport({
    sourceSha256,
    outputSha256,
    styleId: params.styleId,
    adapterMode: adapter.mode,
    managedLabel: adapter.managedLabel,
    fallbackReason,
    entries: auditEntries,
    preservation,
  });

  return {
    reconciledBytes,
    outputSha256,
    sourceSha256,
    adapterMode: adapter.mode,
    managedLabel: adapter.managedLabel,
    fallbackReason,
    preservation,
    auditReport,
  };
}

/**
 * Switch citation style across all existing Mendeley Cite v3 (`MENDELEY_CITATION_v3_`)
 * and/or MCR Standalone CSL (`MCR_CSL_CITATION_v2_`) Content Controls and refresh the
 * smart bibliography + Mendeley webextension state non-destructively.
 */
export async function switchDocxCitationStyle(
  docxBytes: Uint8Array,
  targetStyleId: string,
  options?: { locale?: string },
): Promise<SwitchStyleResult> {
  const immutableInput = new Uint8Array(docxBytes);
  const zip = await JSZip.loadAsync(immutableInput);
  const docEntry = zip.file('word/document.xml');
  if (!docEntry) {
    throw new Error('Invalid DOCX package: missing word/document.xml.');
  }

  const docXml = parseXmlDocument(decodeXmlBytes(await docEntry.async('uint8array')).text);
  const { citationSdts, bibliographySdts } = collectExistingSmartElements(docXml);

  const clusters: FormatClusterInput[] = citationSdts.map((ref) => {
    const rawVisible = ref.sdtContent.textContent ?? '';
    return {
      citationId: ref.citationId,
      mode: ref.mode,
      narrativeAuthorPrefix: extractNarrativeAuthorPrefix(rawVisible, ref.mode, ref.items),
      items: ref.items,
    };
  });

  const formatted = formatDocumentCitationsAndBibliography({
    styleId: targetStyleId,
    locale: options?.locale,
    clusters,
  });

  const mendeleyWebExtEntries: MendeleyCiteWebExtensionEntry[] = [];
  let hasMendeley = false;

  for (const ref of citationSdts) {
    const fmt = formatted.clusters.get(ref.citationId);
    if (!fmt) continue;

    clearCslCharacterFlagsFromSdtPr(ref.sdtPr);
    clearElementChildren(ref.sdtContent);
    for (const run of buildFormattedRuns(docXml, fmt.segments, ref.templateRPr)) {
      ref.sdtContent.appendChild(run);
    }

    if (ref.kind === 'mendeley' && ref.mendeleyPayload) {
      hasMendeley = true;
      ref.mendeleyPayload.manualOverride.citeprocText = fmt.rawCiteprocText;
      const newTag = encodeMendeleyCitationTag(ref.mendeleyPayload);
      ref.tagElement.setAttribute('w:val', newTag);
      mendeleyWebExtEntries.push({
        citationID: ref.mendeleyPayload.citationID,
        properties: ref.mendeleyPayload.properties,
        isEdited: ref.mendeleyPayload.isEdited,
        manualOverride: ref.mendeleyPayload.manualOverride,
        citationTag: newTag,
        citationItems: ref.mendeleyPayload.citationItems,
      });
    } else if (ref.kind === 'mcr-standalone' && ref.mcrPayload) {
      ref.mcrPayload.styleId = targetStyleId;
      ref.mcrPayload.citeprocText = fmt.rawCiteprocText;
      ref.tagElement.setAttribute('w:val', encodeMcrStandaloneCitationTag(ref.mcrPayload));
    }
  }

  let updatedBibliography = false;
  if (bibliographySdts.length > 0 && formatted.bibliographyEntries.length > 0) {
    const bibContent = getDirectChildren(bibliographySdts[0]!, 'sdtContent')[0];
    if (bibContent) {
      const firstBibP = getDirectChildren(bibContent, 'p')[0];
      const firstBibRun = firstBibP ? getDirectChildren(firstBibP, 'r')[0] : undefined;
      const existingBibRPr = firstBibRun ? (getDirectChildren(firstBibRun, 'rPr')[0] ?? null) : null;
      const fallbackCitRPr = citationSdts.find((c) => c.templateRPr !== null)?.templateRPr ?? null;
      const bibRPr = existingBibRPr ?? fallbackCitRPr;
      clearElementChildren(bibContent);
      for (const entrySegments of formatted.bibliographyEntries) {
        bibContent.appendChild(buildBibliographyParagraph(docXml, entrySegments, undefined, bibRPr));
      }
      updatedBibliography = true;
    }
  }

  zip.file('word/document.xml', serializeXmlDocument(docXml));

  if (hasMendeley) {
    const adapter = new MendeleyCiteAdapter();
    await adapter.finalizePackage(zip, {
      style: getCslStyleDescriptor(targetStyleId),
      locale: formatted.locale,
      allCitationEntries: mendeleyWebExtEntries,
      updatedTimestampMs: Date.now(),
    });
  }

  const updatedBytes = await zip.generateAsync({ type: 'uint8array' });
  const outputSha256 = await computeSha256Hex(updatedBytes);

  // Touch helper to keep unused helper reference clean
  void toCanonicalStub;

  return {
    updatedBytes,
    outputSha256,
    styleId: targetStyleId,
    updatedCitationCount: citationSdts.length,
    updatedBibliography,
  };
}
