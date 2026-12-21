import type { RichTextSegment } from '../csl/index.js';
import type { XmlDocument, XmlElement } from '../docx/index.js';
import {
  buildBibliographyParagraph,
  buildFormattedRuns,
  clearCslCharacterFlagsFromSdtPr,
  createWordEl,
  encodeMcrStandaloneCitationTag,
  MCR_STANDALONE_BIBLIOGRAPHY_TAG,
  type AdapterEligibility,
  type CitationAdapter,
  type CreatedCitationSdt,
  type McrStandaloneTagPayload,
  type ResolvedCitationOccurrence,
} from './types.js';

/**
 * Mode 2 — MCR Standalone CSL Adapter (Fallback).
 *
 * Inserts clearly labeled `MCR Citation (Standalone CSL)` Content Controls backed by
 * canonical CSL-JSON and `citeproc-js`. Never spoofs Mendeley Cite webextension metadata.
 */
export class CslStandaloneAdapter implements CitationAdapter {
  readonly mode = 'csl-standalone' as const;
  readonly managedLabel = 'MCR-managed (Standalone CSL)';

  canWriteNatively(): AdapterEligibility {
    return { ok: true, missingUuidKeys: [] };
  }

  createCitationSdt(
    doc: XmlDocument,
    occurrence: ResolvedCitationOccurrence,
    templateRPr: XmlElement | null,
  ): CreatedCitationSdt {
    const payload: McrStandaloneTagPayload = {
      citationID: occurrence.citationId,
      mode: occurrence.mode,
      styleId: occurrence.styleId,
      citeprocText: occurrence.rawCiteprocText,
      citationItems: occurrence.items.map((item) => ({
        id: item.reference.csl.id,
        itemData: item.reference.csl,
        ...(item.locator ? { locator: item.locator } : {}),
        ...(item.locatorLabel ? { label: item.locatorLabel } : {}),
        ...(item.prefix ? { prefix: item.prefix } : {}),
        ...(item.suffix ? { suffix: item.suffix } : {}),
        ...(occurrence.mode === 'suppress-author' || item.suppressAuthor
          ? { 'suppress-author': true }
          : {}),
        ...(occurrence.mode === 'narrative' || item.composite ? { composite: true } : {}),
      })),
    };

    const tagVal = encodeMcrStandaloneCitationTag(payload);

    const sdtEl = createWordEl(doc, 'sdt');
    const sdtPr = createWordEl(doc, 'sdtPr');
    if (templateRPr) {
      sdtPr.appendChild(templateRPr.cloneNode(true));
      clearCslCharacterFlagsFromSdtPr(sdtPr);
    }

    const aliasEl = createWordEl(doc, 'alias');
    aliasEl.setAttribute('w:val', 'MCR Citation (Standalone CSL)');
    sdtPr.appendChild(aliasEl);

    const tagEl = createWordEl(doc, 'tag');
    tagEl.setAttribute('w:val', tagVal);
    sdtPr.appendChild(tagEl);

    const idEl = createWordEl(doc, 'id');
    idEl.setAttribute('w:val', String(occurrence.sdtId));
    sdtPr.appendChild(idEl);

    sdtEl.appendChild(sdtPr);

    const sdtContent = createWordEl(doc, 'sdtContent');
    for (const run of buildFormattedRuns(doc, occurrence.displaySegments, templateRPr)) {
      sdtContent.appendChild(run);
    }
    sdtEl.appendChild(sdtContent);

    return { sdtElement: sdtEl, metadataEntry: payload };
  }

  createBibliographySdt(
    doc: XmlDocument,
    entries: RichTextSegment[][],
    sdtId: number,
    templateRPr: XmlElement | null = null,
  ): XmlElement {
    const sdtEl = createWordEl(doc, 'sdt');
    const sdtPr = createWordEl(doc, 'sdtPr');
    if (templateRPr) {
      sdtPr.appendChild(templateRPr.cloneNode(true));
      clearCslCharacterFlagsFromSdtPr(sdtPr);
    }

    const aliasEl = createWordEl(doc, 'alias');
    aliasEl.setAttribute('w:val', 'MCR Bibliography (Standalone CSL)');
    sdtPr.appendChild(aliasEl);

    const tagEl = createWordEl(doc, 'tag');
    tagEl.setAttribute('w:val', MCR_STANDALONE_BIBLIOGRAPHY_TAG);
    sdtPr.appendChild(tagEl);

    const idEl = createWordEl(doc, 'id');
    idEl.setAttribute('w:val', String(sdtId));
    sdtPr.appendChild(idEl);

    sdtEl.appendChild(sdtPr);

    const sdtContent = createWordEl(doc, 'sdtContent');
    for (const entrySegments of entries) {
      sdtContent.appendChild(buildBibliographyParagraph(doc, entrySegments, undefined, templateRPr));
    }
    if (entries.length === 0) {
      sdtContent.appendChild(createWordEl(doc, 'p'));
    }
    sdtEl.appendChild(sdtContent);
    return sdtEl;
  }
}
