import type JSZip from 'jszip';
import type { RichTextSegment } from '../csl/index.js';
import {
  decodeXmlBytes,
  getAttr,
  getDirectChildren,
  parseXmlDocument,
  serializeXmlDocument,
  type XmlDocument,
  type XmlElement,
} from '../docx/index.js';
import {
  encodeMendeleyCitationTag,
  extractValidUuid,
  MENDELEY_BIBLIOGRAPHY_TAG,
  MENDELEY_WEBEXTENSION_STORE_ID,
  MENDELEY_WEBEXTENSION_VERSION,
  type MendeleyCiteCitationItem,
  type MendeleyCiteTagPayload,
  type MendeleyCiteWebExtensionEntry,
} from '../schema/index.js';
import {
  buildBibliographyParagraph,
  buildFormattedRuns,
  clearCslCharacterFlagsFromSdtPr,
  createWordEl,
  type AdapterEligibility,
  type AdapterFinalizeContext,
  type CitationAdapter,
  type CreatedCitationSdt,
  type ResolvedCitationOccurrence,
} from './types.js';

const WEBEXTENSION_NS = 'http://schemas.microsoft.com/office/webextensions/webextension/2010/11';
const TASKPANES_NS = 'http://schemas.microsoft.com/office/webextensions/taskpanes/2010/11';
const OFFICE_RELS_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG_RELS_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const TASKPANES_REL_TYPE =
  'http://schemas.microsoft.com/office/2011/relationships/webextensiontaskpanes';
const WEBEXTENSION_REL_TYPE =
  'http://schemas.microsoft.com/office/2011/relationships/webextension';

const WEBEXT_PATH = 'word/webextensions/webextension1.xml';
const TASKPANES_PATH = 'word/webextensions/taskpanes.xml';
const TASKPANES_RELS_PATH = 'word/webextensions/_rels/taskpanes.xml.rels';

function generateWebExtGuid(): string {
  const randomUuid = globalThis.crypto?.randomUUID?.();
  if (randomUuid) return `{${randomUuid.toUpperCase()}}`;
  return `{5C1098D6-7D9C-4C5C-92F7-1AE7714064DE}`;
}

function setWeProperty(doc: XmlDocument, propsEl: XmlElement, name: string, value: string): void {
  const existing = getDirectChildren(propsEl, 'property').find((el) => el.getAttribute('name') === name);
  if (existing) {
    existing.setAttribute('value', value);
    return;
  }
  const prop = doc.createElementNS(WEBEXTENSION_NS, 'we:property');
  prop.setAttribute('name', name);
  prop.setAttribute('value', value);
  propsEl.appendChild(prop);
}

function ensureContentTypesOverride(
  xml: string,
  partName: string,
  contentType: string,
): string {
  const doc = parseXmlDocument(xml);
  const root = doc.documentElement;
  if (!root) return xml;
  const overrides = getDirectChildren(root, 'Override');
  if (overrides.some((el) => el.getAttribute('PartName') === partName)) {
    return xml;
  }
  const overrideEl = doc.createElementNS(root.namespaceURI ?? null, 'Override');
  overrideEl.setAttribute('PartName', partName);
  overrideEl.setAttribute('ContentType', contentType);
  root.appendChild(overrideEl);
  return serializeXmlDocument(doc);
}

function ensureRootTaskpanesRelationship(relsXml: string): string {
  const doc = parseXmlDocument(relsXml);
  const root = doc.documentElement;
  if (!root) return relsXml;
  const rels = getDirectChildren(root, 'Relationship');
  if (rels.some((el) => el.getAttribute('Type') === TASKPANES_REL_TYPE)) {
    return relsXml;
  }
  const usedIds = new Set(rels.map((el) => el.getAttribute('Id') ?? ''));
  let n = rels.length + 1;
  while (usedIds.has(`rId${n}`)) n += 1;

  const relEl = doc.createElementNS(root.namespaceURI ?? PKG_RELS_NS, 'Relationship');
  relEl.setAttribute('Id', `rId${n}`);
  relEl.setAttribute('Type', TASKPANES_REL_TYPE);
  relEl.setAttribute('Target', 'word/webextensions/taskpanes.xml');
  root.appendChild(relEl);
  return serializeXmlDocument(doc);
}

/**
 * Mode 1 — Native Mendeley Cite Adapter (verified against `mendeley-apa.docx` and
 * `mendeley-vancouver-ama.docx` in Milestone 1).
 *
 * Writes `MENDELEY_CITATION_v3_<base64>` `<w:sdt>` Content Controls, `MENDELEY_BIBLIOGRAPHY`,
 * and synchronized `word/webextensions/webextension1.xml` task-pane state.
 * Refuses to fabricate UUIDs when any reference lacks a verified Mendeley Document UUID.
 */
export class MendeleyCiteAdapter implements CitationAdapter {
  readonly mode = 'mendeley-cite' as const;
  readonly managedLabel = 'Native Mendeley Cite (v3)';

  canWriteNatively(occurrences: ResolvedCitationOccurrence[]): AdapterEligibility {
    const missing = new Set<string>();
    for (const occ of occurrences) {
      for (const item of occ.items) {
        if (!extractValidUuid(item.reference.mendeley_uuid)) {
          missing.add(item.reference.source_record_key);
        }
      }
    }
    return {
      ok: missing.size === 0,
      missingUuidKeys: Array.from(missing),
    };
  }

  createCitationSdt(
    doc: XmlDocument,
    occurrence: ResolvedCitationOccurrence,
    templateRPr: XmlElement | null,
  ): CreatedCitationSdt {
    const citationItems: MendeleyCiteCitationItem[] = occurrence.items.map((item) => {
      const uuid = extractValidUuid(item.reference.mendeley_uuid);
      if (!uuid) {
        throw new Error(
          `MendeleyCiteAdapter cannot fabricate UUID for reference "${item.reference.source_record_key}".`,
        );
      }
      const isComposite = occurrence.mode === 'narrative' || Boolean(item.composite);
      const isSuppressAuthor = occurrence.mode === 'suppress-author' || Boolean(item.suppressAuthor);
      const entry: MendeleyCiteCitationItem = {
        id: uuid,
        itemData: {
          ...item.reference.csl,
          id: uuid,
        },
        isTemporary: false,
      };
      if (item.locator) {
        entry.displayAs = isComposite ? 'composite' : 'original';
        entry.label = item.locatorLabel ?? 'page';
        entry.locator = item.locator;
      } else if (isComposite) {
        entry.displayAs = 'composite';
      }
      if (isSuppressAuthor) entry['suppress-author'] = true;
      if (isComposite) entry.composite = true;
      if (isSuppressAuthor || isComposite) entry['author-only'] = false;
      if (item.prefix) entry.prefix = item.prefix;
      if (item.suffix) entry.suffix = item.suffix;
      return entry;
    });

    const isCompositeMode =
      occurrence.mode === 'narrative' || citationItems.some((c) => Boolean(c.composite));

    const payload: MendeleyCiteTagPayload = {
      citationID: occurrence.citationId,
      properties: {
        noteIndex: 0,
        ...(isCompositeMode ? { mode: 'composite' } : {}),
      },
      isEdited: false,
      manualOverride: {
        isManuallyOverridden: false,
        citeprocText: occurrence.rawCiteprocText,
        manualOverrideText: '',
      },
      citationItems,
    };

    const citationTag = encodeMendeleyCitationTag(payload);

    const sdtEl = createWordEl(doc, 'sdt');
    const sdtPr = createWordEl(doc, 'sdtPr');
    if (templateRPr) {
      sdtPr.appendChild(templateRPr.cloneNode(true));
    }
    const tagEl = createWordEl(doc, 'tag');
    tagEl.setAttribute('w:val', citationTag);
    sdtPr.appendChild(tagEl);

    const idEl = createWordEl(doc, 'id');
    idEl.setAttribute('w:val', String(occurrence.sdtId));
    sdtPr.appendChild(idEl);

    const placeholderEl = createWordEl(doc, 'placeholder');
    const docPartEl = createWordEl(doc, 'docPart');
    docPartEl.setAttribute('w:val', 'DefaultPlaceholder_-1854013440');
    placeholderEl.appendChild(docPartEl);
    sdtPr.appendChild(placeholderEl);
    if (templateRPr) {
      sdtPr.appendChild(templateRPr.cloneNode(true));
      clearCslCharacterFlagsFromSdtPr(sdtPr);
    }
    sdtEl.appendChild(sdtPr);

    const sdtContent = createWordEl(doc, 'sdtContent');
    for (const run of buildFormattedRuns(doc, occurrence.displaySegments, templateRPr)) {
      sdtContent.appendChild(run);
    }
    sdtEl.appendChild(sdtContent);

    const metadataEntry: MendeleyCiteWebExtensionEntry = {
      citationID: payload.citationID,
      properties: payload.properties,
      isEdited: false,
      manualOverride: payload.manualOverride,
      citationTag,
      citationItems: payload.citationItems,
    };

    return { sdtElement: sdtEl, metadataEntry };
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

    const tagEl = createWordEl(doc, 'tag');
    tagEl.setAttribute('w:val', MENDELEY_BIBLIOGRAPHY_TAG);
    sdtPr.appendChild(tagEl);

    const idEl = createWordEl(doc, 'id');
    idEl.setAttribute('w:val', String(sdtId));
    sdtPr.appendChild(idEl);

    const placeholderEl = createWordEl(doc, 'placeholder');
    const docPartEl = createWordEl(doc, 'docPart');
    docPartEl.setAttribute('w:val', 'DefaultPlaceholder_-1854013440');
    placeholderEl.appendChild(docPartEl);
    sdtPr.appendChild(placeholderEl);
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

  async finalizePackage(zip: JSZip, context: AdapterFinalizeContext): Promise<void> {
    const existingWebExt = zip.file(WEBEXT_PATH);
    let webExtDoc: XmlDocument;

    if (existingWebExt) {
      const bytes = await existingWebExt.async('uint8array');
      webExtDoc = parseXmlDocument(decodeXmlBytes(bytes).text);
    } else {
      const guid = generateWebExtGuid();
      webExtDoc = parseXmlDocument(
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<we:webextension xmlns:we="${WEBEXTENSION_NS}" id="${guid}">
  <we:reference id="${MENDELEY_WEBEXTENSION_STORE_ID}" version="${MENDELEY_WEBEXTENSION_VERSION}" store="en-US" storeType="OMEX"/>
  <we:alternateReferences>
    <we:reference id="${MENDELEY_WEBEXTENSION_STORE_ID.toUpperCase()}" version="${MENDELEY_WEBEXTENSION_VERSION}" store="" storeType="OMEX"/>
  </we:alternateReferences>
  <we:properties/>
  <we:bindings/>
  <we:snapshot xmlns:r="${OFFICE_RELS_NS}"/>
</we:webextension>`,
      );
    }

    const root = webExtDoc.documentElement;
    if (!root) {
      throw new Error('Failed to build Mendeley Cite webextension XML root.');
    }
    let propsEl = getDirectChildren(root, 'properties')[0];
    if (!propsEl) {
      propsEl = webExtDoc.createElementNS(WEBEXTENSION_NS, 'we:properties');
      root.appendChild(propsEl);
    }

    setWeProperty(webExtDoc, propsEl, 'MENDELEY_BIBLIOGRAPHY_IS_DIRTY', 'false');
    setWeProperty(
      webExtDoc,
      propsEl,
      'MENDELEY_BIBLIOGRAPHY_LAST_MODIFIED',
      String(context.updatedTimestampMs),
    );
    setWeProperty(
      webExtDoc,
      propsEl,
      'MENDELEY_CITATIONS',
      JSON.stringify(context.allCitationEntries),
    );
    setWeProperty(
      webExtDoc,
      propsEl,
      'MENDELEY_CITATIONS_LOCALE_CODE',
      JSON.stringify(context.locale),
    );
    setWeProperty(
      webExtDoc,
      propsEl,
      'MENDELEY_CITATIONS_STYLE',
      JSON.stringify(context.style),
    );

    zip.file(WEBEXT_PATH, serializeXmlDocument(webExtDoc));

    if (!zip.file(TASKPANES_PATH)) {
      zip.file(
        TASKPANES_PATH,
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<wetp:taskpanes xmlns:wetp="${TASKPANES_NS}">
  <wetp:taskpane dockstate="right" visibility="0" width="350" row="0">
    <wetp:webextensionref xmlns:r="${OFFICE_RELS_NS}" r:id="rId1"/>
  </wetp:taskpane>
</wetp:taskpanes>`,
      );
    }

    if (!zip.file(TASKPANES_RELS_PATH)) {
      zip.file(
        TASKPANES_RELS_PATH,
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="${PKG_RELS_NS}">
  <Relationship Id="rId1" Type="${WEBEXTENSION_REL_TYPE}" Target="webextension1.xml"/>
</Relationships>`,
      );
    }

    const rootRelsFile = zip.file('_rels/.rels');
    if (rootRelsFile) {
      const relsText = decodeXmlBytes(await rootRelsFile.async('uint8array')).text;
      zip.file('_rels/.rels', ensureRootTaskpanesRelationship(relsText));
    }

    const contentTypesFile = zip.file('[Content_Types].xml');
    if (contentTypesFile) {
      let ctText = decodeXmlBytes(await contentTypesFile.async('uint8array')).text;
      ctText = ensureContentTypesOverride(
        ctText,
        '/word/webextensions/taskpanes.xml',
        'application/vnd.ms-office.webextensiontaskpanes+xml',
      );
      ctText = ensureContentTypesOverride(
        ctText,
        '/word/webextensions/webextension1.xml',
        'application/vnd.ms-office.webextension+xml',
      );
      zip.file('[Content_Types].xml', ctText);
    }
  }
}

export { getAttr };
