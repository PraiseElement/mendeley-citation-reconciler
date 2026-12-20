import {
  MENDELEY_BIBLIOGRAPHY_TAG,
  MENDELEY_CITATION_TAG_PREFIX,
} from '../schema/index.js';
import {
  getAttr,
  getDirectChildren,
  getLocalName,
  isTag,
  type XmlDocument,
  type XmlElement,
  type XmlNode,
} from './xml-dom.js';

export type ProtectedRangeReason =
  | 'existing-mendeley-sdt'
  | 'existing-other-sdt'
  | 'existing-word-field'
  | 'equation'
  | 'bibliography-section';

export interface ProtectedCharRange {
  start: number;
  end: number;
  reason: ProtectedRangeReason;
  detail?: string;
}

export interface RunSegmentEntry {
  runElement: XmlElement;
  runIndex: number;
  textElement: XmlElement | null;
  startOffset: number;
  endOffset: number;
  text: string;
  isSplittableText: boolean;
}

export interface CharRunCoordinate {
  segmentIndex: number;
  runIndex: number;
  charOffsetInSegment: number;
}

export type ParagraphContainerKind = 'body' | 'table-cell';

export interface IndexedParagraph {
  paragraphIndex: number;
  xmlPart: string;
  paragraphElement: XmlElement;
  paraId?: string;
  styleId?: string;
  containerKind: ParagraphContainerKind;
  fullText: string;
  italicSpans: Array<{ start: number; end: number; text: string }>;
  segments: RunSegmentEntry[];
  charToCoord: Array<CharRunCoordinate | null>;
  protectedRanges: ProtectedCharRange[];
  isInsideSmartBibliographySdt: boolean;
}

export interface IsolatedRunSpan {
  targetRuns: XmlElement[];
  clonedRPr: XmlElement | null;
  extractedText: string;
}

function getSdtTagValue(sdtEl: XmlElement): string | undefined {
  const sdtPr = getDirectChildren(sdtEl, 'sdtPr')[0];
  if (!sdtPr) return undefined;
  const tagEl = getDirectChildren(sdtPr, 'tag')[0];
  return tagEl ? getAttr(tagEl, 'val') : undefined;
}

function isRunItalic(runEl: XmlElement): boolean {
  const rPr = getDirectChildren(runEl, 'rPr')[0];
  if (!rPr) return false;
  const iEl = getDirectChildren(rPr, 'i')[0];
  if (!iEl) return false;
  const val = getAttr(iEl, 'val');
  if (val === '0' || val === 'false' || val === 'off') return false;
  return true;
}

function collectVisibleText(node: XmlNode): string {
  const chunks: string[] = [];
  function walk(n: XmlNode): void {
    if (n.nodeType !== 1) return;
    const el = n as XmlElement;
    const local = getLocalName(el);
    if (local === 'sdtPr' || local === 'instrText' || local === 'del' || local === 'delText') {
      return;
    }
    if (local === 't') {
      chunks.push(el.textContent ?? '');
      return;
    }
    if (local === 'tab') {
      chunks.push('\t');
      return;
    }
    if (local === 'br' || local === 'cr') {
      chunks.push('\n');
      return;
    }
    if (local === 'noBreakHyphen') {
      chunks.push('-');
      return;
    }
    for (let i = 0; i < el.childNodes.length; i += 1) {
      const child = el.childNodes.item(i);
      if (child) walk(child);
    }
  }
  walk(node);
  return chunks.join('');
}

function getParagraphStyleId(pEl: XmlElement): string | undefined {
  const pPr = getDirectChildren(pEl, 'pPr')[0];
  if (!pPr) return undefined;
  const pStyle = getDirectChildren(pPr, 'pStyle')[0];
  return pStyle ? getAttr(pStyle, 'val') : undefined;
}

/**
 * Build a complete character-to-XML-run index for a single `<w:p>` paragraph element.
 */
export function indexParagraph(
  pEl: XmlElement,
  paragraphIndex: number,
  options?: {
    xmlPart?: string;
    containerKind?: ParagraphContainerKind;
    isInsideSmartBibliographySdt?: boolean;
  },
): IndexedParagraph {
  const textParts: string[] = [];
  let cursor = 0;
  let runCounter = 0;

  const segments: RunSegmentEntry[] = [];
  const charToCoord: Array<CharRunCoordinate | null> = [];
  const protectedRanges: ProtectedCharRange[] = [];
  const italicSpans: Array<{ start: number; end: number; text: string }> = [];

  let fieldDepth = 0;
  const fieldResultActive: boolean[] = [];

  function appendProtectedText(text: string, reason: ProtectedRangeReason, detail?: string): void {
    if (!text) return;
    const start = cursor;
    textParts.push(text);
    for (let i = 0; i < text.length; i += 1) {
      charToCoord.push(null);
    }
    cursor += text.length;
    protectedRanges.push({ start, end: cursor, reason, detail });
  }

  function appendPlainSegment(
    runEl: XmlElement,
    runIdx: number,
    textEl: XmlElement | null,
    text: string,
    isSplittableText: boolean,
    italic: boolean,
  ): void {
    if (!text) return;
    const start = cursor;
    const segIdx = segments.length;
    textParts.push(text);
    for (let i = 0; i < text.length; i += 1) {
      charToCoord.push(
        isSplittableText
          ? { segmentIndex: segIdx, runIndex: runIdx, charOffsetInSegment: i }
          : null,
      );
    }
    cursor += text.length;
    segments.push({
      runElement: runEl,
      runIndex: runIdx,
      textElement: textEl,
      startOffset: start,
      endOffset: cursor,
      text,
      isSplittableText,
    });
    if (italic) {
      const prev = italicSpans[italicSpans.length - 1];
      if (prev && prev.end === start) {
        prev.end = cursor;
        prev.text += text;
      } else {
        italicSpans.push({ start, end: cursor, text });
      }
    }
  }

  function processRun(runEl: XmlElement): void {
    const thisRunIdx = runCounter;
    runCounter += 1;
    const italic = isRunItalic(runEl);

    for (let i = 0; i < runEl.childNodes.length; i += 1) {
      const child = runEl.childNodes.item(i);
      if (!child || child.nodeType !== 1) continue;
      const childEl = child as XmlElement;
      const local = getLocalName(childEl);

      if (local === 'fldChar') {
        const fldType = getAttr(childEl, 'fldCharType');
        if (fldType === 'begin') {
          fieldDepth += 1;
          fieldResultActive.push(false);
        } else if (fldType === 'separate' && fieldResultActive.length > 0) {
          fieldResultActive[fieldResultActive.length - 1] = true;
        } else if (fldType === 'end' && fieldDepth > 0) {
          fieldDepth -= 1;
          fieldResultActive.pop();
        }
        continue;
      }

      if (local === 'instrText' || local === 'rPr' || local === 'lastRenderedPageBreak') {
        continue;
      }

      const inActiveField = fieldDepth > 0;
      const inFieldResult = inActiveField && fieldResultActive.every(Boolean);

      if (local === 't') {
        const text = childEl.textContent ?? '';
        if (inActiveField) {
          if (inFieldResult) {
            appendProtectedText(text, 'existing-word-field');
          }
        } else {
          appendPlainSegment(runEl, thisRunIdx, childEl, text, true, italic);
        }
        continue;
      }

      if (local === 'tab') {
        if (inActiveField) {
          if (inFieldResult) appendProtectedText('\t', 'existing-word-field');
        } else {
          appendPlainSegment(runEl, thisRunIdx, null, '\t', false, italic);
        }
        continue;
      }

      if (local === 'br' || local === 'cr') {
        if (inActiveField) {
          if (inFieldResult) appendProtectedText('\n', 'existing-word-field');
        } else {
          appendPlainSegment(runEl, thisRunIdx, null, '\n', false, italic);
        }
        continue;
      }

      if (local === 'noBreakHyphen') {
        if (inActiveField) {
          if (inFieldResult) appendProtectedText('-', 'existing-word-field');
        } else {
          appendPlainSegment(runEl, thisRunIdx, null, '-', false, italic);
        }
      }
    }
  }

  function walkInlineChildren(container: XmlElement): void {
    for (let i = 0; i < container.childNodes.length; i += 1) {
      const child = container.childNodes.item(i);
      if (!child || child.nodeType !== 1) continue;
      const el = child as XmlElement;
      const local = getLocalName(el);

      if (
        local === 'pPr' ||
        local === 'del' ||
        local === 'proofErr' ||
        local === 'bookmarkStart' ||
        local === 'bookmarkEnd' ||
        local === 'commentRangeStart' ||
        local === 'commentRangeEnd'
      ) {
        continue;
      }

      if (local === 'sdt') {
        const tag = getSdtTagValue(el);
        const isMendeley =
          Boolean(tag) &&
          (tag!.startsWith(MENDELEY_CITATION_TAG_PREFIX) || tag === MENDELEY_BIBLIOGRAPHY_TAG);
        const sdtContent = getDirectChildren(el, 'sdtContent')[0];
        const visibleText = sdtContent ? collectVisibleText(sdtContent) : '';
        appendProtectedText(
          visibleText,
          isMendeley ? 'existing-mendeley-sdt' : 'existing-other-sdt',
          tag,
        );
        continue;
      }

      if (local === 'fldSimple') {
        const instr = getAttr(el, 'instr');
        const visibleText = collectVisibleText(el);
        appendProtectedText(visibleText, 'existing-word-field', instr);
        continue;
      }

      if (local === 'oMath' || local === 'oMathPara') {
        const eqText = collectVisibleText(el);
        appendProtectedText(eqText, 'equation');
        continue;
      }

      if (local === 'r') {
        processRun(el);
        continue;
      }

      // Walk through non-destructive wrappers such as <w:ins>, <w:hyperlink>, <w:smartTag>
      if (local === 'ins' || local === 'hyperlink' || local === 'smartTag' || local === 'moveTo') {
        walkInlineChildren(el);
      }
    }
  }

  walkInlineChildren(pEl);

  const fullText = textParts.join('');
  return {
    paragraphIndex,
    xmlPart: options?.xmlPart ?? 'word/document.xml',
    paragraphElement: pEl,
    paraId: getAttr(pEl, 'paraId', 'w14'),
    styleId: getParagraphStyleId(pEl),
    containerKind: options?.containerKind ?? 'body',
    fullText,
    italicSpans,
    segments,
    charToCoord,
    protectedRanges,
    isInsideSmartBibliographySdt: options?.isInsideSmartBibliographySdt ?? false,
  };
}

/**
 * Index all `<w:p>` paragraphs in `word/document.xml` in document order, tracking
 * table cells and existing `MENDELEY_BIBLIOGRAPHY` Content Controls.
 */
export function indexDocumentParagraphs(
  doc: XmlDocument,
  xmlPart = 'word/document.xml',
): IndexedParagraph[] {
  const results: IndexedParagraph[] = [];
  const root = doc.documentElement;
  if (!root) return results;

  const body = getDirectChildren(root, 'body')[0] ?? root;

  function walkBlock(
    node: XmlNode,
    containerKind: ParagraphContainerKind,
    inSmartBib: boolean,
  ): void {
    for (let i = 0; i < node.childNodes.length; i += 1) {
      const child = node.childNodes.item(i);
      if (!child || child.nodeType !== 1) continue;
      const el = child as XmlElement;
      const local = getLocalName(el);

      if (local === 'p') {
        results.push(
          indexParagraph(el, results.length, {
            xmlPart,
            containerKind,
            isInsideSmartBibliographySdt: inSmartBib,
          }),
        );
        continue;
      }

      if (local === 'tc') {
        walkBlock(el, 'table-cell', inSmartBib);
        continue;
      }

      if (local === 'sdt') {
        const tag = getSdtTagValue(el);
        const nowInSmartBib = inSmartBib || tag === MENDELEY_BIBLIOGRAPHY_TAG;
        const sdtContent = getDirectChildren(el, 'sdtContent')[0];
        if (sdtContent) {
          walkBlock(sdtContent, containerKind, nowInSmartBib);
        }
        continue;
      }

      if (local === 'tbl' || local === 'tr' || local === 'txbxContent' || local === 'body') {
        walkBlock(el, containerKind, inSmartBib);
      }
    }
  }

  walkBlock(body, 'body', false);
  return results;
}

/**
 * Check whether `[start, end)` overlaps any protected region in the indexed paragraph.
 */
export function overlapsProtectedRange(
  para: IndexedParagraph,
  start: number,
  end: number,
): boolean {
  for (const range of para.protectedRanges) {
    if (start < range.end && end > range.start) {
      return true;
    }
  }
  return false;
}

function setTextElementValue(textEl: XmlElement, value: string): void {
  textEl.textContent = value;
  if (/^\s|\s$/.test(value)) {
    textEl.setAttribute('xml:space', 'preserve');
  } else if (textEl.hasAttribute('xml:space')) {
    textEl.removeAttribute('xml:space');
  }
}

function createElementLike(doc: XmlDocument, template: XmlElement): XmlElement {
  return template.namespaceURI
    ? doc.createElementNS(template.namespaceURI, template.tagName)
    : doc.createElement(template.tagName);
}

function createSplitRunFromTemplate(
  doc: XmlDocument,
  templateRun: XmlElement,
  templateText: XmlElement,
  newText: string,
): XmlElement {
  const newRun = createElementLike(doc, templateRun);
  // Copy non-rsid attributes or all attributes from template run
  for (let i = 0; i < templateRun.attributes.length; i += 1) {
    const attr = templateRun.attributes.item(i);
    if (attr) {
      newRun.setAttribute(attr.name, attr.value);
    }
  }
  const rPr = getDirectChildren(templateRun, 'rPr')[0];
  if (rPr) {
    newRun.appendChild(rPr.cloneNode(true));
  }
  const newTextEl = createElementLike(doc, templateText);
  setTextElementValue(newTextEl, newText);
  newRun.appendChild(newTextEl);
  return newRun;
}

function normalizeMultiTextRunIfNeeded(
  doc: XmlDocument,
  runEl: XmlElement,
  targetTextEl: XmlElement,
): void {
  const tChildren = getDirectChildren(runEl, 't');
  if (tChildren.length <= 1) return;

  const parent = runEl.parentNode;
  if (!parent) return;

  const rPr = getDirectChildren(runEl, 'rPr')[0] ?? null;
  const nonPrChildren: XmlNode[] = [];
  for (let i = 0; i < runEl.childNodes.length; i += 1) {
    const child = runEl.childNodes.item(i);
    if (child && !(child.nodeType === 1 && getLocalName(child) === 'rPr')) {
      nonPrChildren.push(child);
    }
  }

  for (const child of nonPrChildren) {
    const singleRun = createElementLike(doc, runEl);
    for (let i = 0; i < runEl.attributes.length; i += 1) {
      const attr = runEl.attributes.item(i);
      if (attr) singleRun.setAttribute(attr.name, attr.value);
    }
    if (rPr) singleRun.appendChild(rPr.cloneNode(true));
    singleRun.appendChild(child);
    if (child === targetTextEl) {
      // ensure insertion order preserved
    }
    parent.insertBefore(singleRun, runEl);
  }
  parent.removeChild(runEl);
}

/**
 * Execute SDD Section 8 four-step Run-Boundary Resolution on a `<w:p>` element:
 * 1. Build fresh character-to-run index and validate span is unprotected.
 * 2. Split boundary `<w:r>` nodes into prefix / target / suffix while cloning `<w:rPr>`
 *    and preserving boundary whitespace with `xml:space="preserve"`.
 * 3. Strip non-semantic `<w:proofErr>` markers strictly inside the target span and
 *    relocate any bookmark/comment markers outside the target run slice so Word stays valid.
 * 4. Return the contiguous target `<w:r>` slice ready for adapter replacement.
 */
export function isolateCitationRunSpan(
  paragraphElement: XmlElement,
  startOffset: number,
  endOffset: number,
): IsolatedRunSpan {
  const doc = paragraphElement.ownerDocument;
  if (!doc) {
    throw new Error('Paragraph element has no ownerDocument.');
  }

  let indexed = indexParagraph(paragraphElement, 0);
  if (startOffset < 0 || endOffset > indexed.fullText.length || startOffset >= endOffset) {
    throw new Error(
      `Invalid citation span [${startOffset}, ${endOffset}) for paragraph length ${indexed.fullText.length}.`,
    );
  }
  if (overlapsProtectedRange(indexed, startOffset, endOffset)) {
    throw new Error(`Citation span [${startOffset}, ${endOffset}) overlaps a protected region.`);
  }
  for (let i = startOffset; i < endOffset; i += 1) {
    if (!indexed.charToCoord[i]) {
      throw new Error(`Citation span [${startOffset}, ${endOffset}) includes non-splittable content at offset ${i}.`);
    }
  }

  const extractedText = indexed.fullText.slice(startOffset, endOffset);

  // Step 2a: Ensure start boundary run has a single <w:t> and split if mid-run
  const startCoord = indexed.charToCoord[startOffset]!;
  const startSeg = indexed.segments[startCoord.segmentIndex]!;
  if (startSeg.textElement && getDirectChildren(startSeg.runElement, 't').length > 1) {
    normalizeMultiTextRunIfNeeded(doc, startSeg.runElement, startSeg.textElement);
    indexed = indexParagraph(paragraphElement, 0);
  }

  const startCoord2 = indexed.charToCoord[startOffset]!;
  const startSeg2 = indexed.segments[startCoord2.segmentIndex]!;
  if (startCoord2.charOffsetInSegment > 0 && startSeg2.textElement) {
    const parent = startSeg2.runElement.parentNode;
    if (!parent) throw new Error('Start run has no parent node.');
    const prefixText = startSeg2.text.slice(0, startCoord2.charOffsetInSegment);
    const remainderText = startSeg2.text.slice(startCoord2.charOffsetInSegment);
    const prefixRun = createSplitRunFromTemplate(
      doc,
      startSeg2.runElement,
      startSeg2.textElement,
      prefixText,
    );
    parent.insertBefore(prefixRun, startSeg2.runElement);
    setTextElementValue(startSeg2.textElement, remainderText);
    indexed = indexParagraph(paragraphElement, 0);
  }

  // Step 2b: Ensure end boundary run has a single <w:t> and split if mid-run
  const lastCharCoord = indexed.charToCoord[endOffset - 1]!;
  const endSeg = indexed.segments[lastCharCoord.segmentIndex]!;
  if (endSeg.textElement && getDirectChildren(endSeg.runElement, 't').length > 1) {
    normalizeMultiTextRunIfNeeded(doc, endSeg.runElement, endSeg.textElement);
    indexed = indexParagraph(paragraphElement, 0);
  }

  const lastCharCoord2 = indexed.charToCoord[endOffset - 1]!;
  const endSeg2 = indexed.segments[lastCharCoord2.segmentIndex]!;
  const relEnd = lastCharCoord2.charOffsetInSegment + 1;
  if (relEnd < endSeg2.text.length && endSeg2.textElement) {
    const parent = endSeg2.runElement.parentNode;
    if (!parent) throw new Error('End run has no parent node.');
    const targetPart = endSeg2.text.slice(0, relEnd);
    const suffixPart = endSeg2.text.slice(relEnd);
    const suffixRun = createSplitRunFromTemplate(
      doc,
      endSeg2.runElement,
      endSeg2.textElement,
      suffixPart,
    );
    setTextElementValue(endSeg2.textElement, targetPart);
    if (endSeg2.runElement.nextSibling) {
      parent.insertBefore(suffixRun, endSeg2.runElement.nextSibling);
    } else {
      parent.appendChild(suffixRun);
    }
    indexed = indexParagraph(paragraphElement, 0);
  }

  // Step 3: Collect exact contiguous target slice, strip <w:proofErr>, preserve bookmarks/comments
  const finalStartCoord = indexed.charToCoord[startOffset]!;
  const finalEndCoord = indexed.charToCoord[endOffset - 1]!;
  const firstRun = indexed.segments[finalStartCoord.segmentIndex]!.runElement;
  const lastRun = indexed.segments[finalEndCoord.segmentIndex]!.runElement;

  const firstRunRPr = getDirectChildren(firstRun, 'rPr')[0];
  const clonedRPr = firstRunRPr ? (firstRunRPr.cloneNode(true) as XmlElement) : null;

  const containerParent = firstRun.parentNode;
  if (!containerParent) {
    throw new Error('Target start run has no parent container.');
  }

  const targetRuns: XmlElement[] = [];
  const proofErrToRemove: XmlElement[] = [];
  const markersToRelocateBefore: XmlElement[] = [];
  const markersToRelocateAfter: XmlElement[] = [];

  let cursorNode: XmlNode | null = firstRun;
  while (cursorNode) {
    const nextNode: XmlNode | null = cursorNode.nextSibling;
    if (cursorNode.nodeType === 1) {
      const el = cursorNode as XmlElement;
      if (isTag(el, 'r')) {
        targetRuns.push(el);
      } else if (isTag(el, 'proofErr')) {
        proofErrToRemove.push(el);
      } else if (isTag(el, 'bookmarkStart') || isTag(el, 'commentRangeStart')) {
        markersToRelocateBefore.push(el);
      } else if (isTag(el, 'bookmarkEnd') || isTag(el, 'commentRangeEnd')) {
        markersToRelocateAfter.push(el);
      }
    }
    if (cursorNode === lastRun) {
      break;
    }
    cursorNode = nextNode;
  }

  for (const proofErr of proofErrToRemove) {
    proofErr.parentNode?.removeChild(proofErr);
  }
  for (const marker of markersToRelocateBefore) {
    containerParent.insertBefore(marker, firstRun);
  }
  const afterAnchor = lastRun.nextSibling;
  for (const marker of markersToRelocateAfter) {
    if (afterAnchor) {
      containerParent.insertBefore(marker, afterAnchor);
    } else {
      containerParent.appendChild(marker);
    }
  }

  return {
    targetRuns,
    clonedRPr,
    extractedText,
  };
}
