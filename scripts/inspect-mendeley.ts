import { mkdir, readFile, writeFile } from 'node:fs/promises';
import { dirname, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { type Element as XmlElement, type Node as XmlNode } from '@xmldom/xmldom';
import JSZip from 'jszip';
import {
  decodeZipText,
  extractEmbeddedPayloads,
  extractOoxmlText,
  formatXml,
  getDescendantsByLocalName,
  getDirectChildrenByLocalName,
  getLocalName,
  getXmlAttr,
  isXmlPath,
  parseXmlDom,
  sha256Hex,
  type EmbeddedPayloads,
} from './xml-utils.js';

export type ZipEntryCategory =
  | 'DOCUMENT'
  | 'CUSTOM_XML'
  | 'RELS'
  | 'WEBEXTENSION'
  | 'DOC_PROPS'
  | 'OTHER';

export interface ZipManifestEntry {
  path: string;
  sizeBytes: number;
  category: ZipEntryCategory;
  sha256: string;
  encoding?: string;
}

export interface RelEntry {
  sourcePart: string;
  id: string;
  type: string;
  target: string;
  targetMode?: string;
}

export interface SdtInspection {
  index: number;
  part: string;
  nested: boolean;
  id?: string;
  alias?: string;
  tag?: string;
  lock?: string;
  showingPlaceholder: boolean;
  dataBinding?: {
    storeItemID?: string;
    xpath?: string;
    prefixMappings?: string;
  };
  innerText: string;
  payloads: EmbeddedPayloads;
  rawXml: string;
}

export interface FieldInspection {
  index: number;
  part: string;
  kind: 'fldSimple' | 'fldChar';
  instr: string;
  innerText: string;
  payloads: EmbeddedPayloads;
  rawXml: string;
}

export interface CustomXmlInspection {
  path: string;
  kind: 'item' | 'itemProps' | 'other';
  encoding: string;
  rootTag: string;
  rootNamespace?: string;
  storeItemID?: string;
  decodedXml: string;
  payloads: EmbeddedPayloads;
}

export interface WebExtensionInspection {
  path: string;
  encoding: string;
  decodedXml: string;
  payloads: EmbeddedPayloads;
}

export interface DocxInspectionReport {
  label: string;
  byteSize: number;
  sha256: string;
  manifest: ZipManifestEntry[];
  highlightedRels: RelEntry[];
  sdts: SdtInspection[];
  fields: FieldInspection[];
  customXmlParts: CustomXmlInspection[];
  webExtensions: WebExtensionInspection[];
}

function classifyZipEntry(path: string): ZipEntryCategory {
  const lower = path.toLowerCase();
  if (lower.startsWith('customxml/')) return 'CUSTOM_XML';
  if (lower.endsWith('.rels')) return 'RELS';
  if (
    lower === 'word/document.xml' ||
    lower === 'word/footnotes.xml' ||
    lower === 'word/endnotes.xml' ||
    /^word\/(header|footer)\d*\.xml$/.test(lower)
  ) {
    return 'DOCUMENT';
  }
  if (lower.startsWith('word/webextensions/')) return 'WEBEXTENSION';
  if (lower.startsWith('docprops/')) return 'DOC_PROPS';
  return 'OTHER';
}

function parseRelsPart(sourcePart: string, xml: string): RelEntry[] {
  const doc = parseXmlDom(xml);
  if (!doc) return [];
  const relEls = getDescendantsByLocalName(doc, 'Relationship');
  return relEls.map((el) => ({
    sourcePart,
    id: getXmlAttr(el, 'Id') ?? '',
    type: getXmlAttr(el, 'Type') ?? '',
    target: getXmlAttr(el, 'Target') ?? '',
    targetMode: getXmlAttr(el, 'TargetMode'),
  }));
}

function hasAncestorLocalName(node: XmlNode, targetLocalName: string): boolean {
  let curr = node.parentNode;
  while (curr) {
    if (curr.nodeType === 1 && getLocalName(curr) === targetLocalName) {
      return true;
    }
    curr = curr.parentNode;
  }
  return false;
}

function inspectSdtsInPart(partName: string, xml: string): SdtInspection[] {
  const doc = parseXmlDom(xml);
  if (!doc) return [];

  const sdtEls = getDescendantsByLocalName(doc, 'sdt');
  return sdtEls.map((sdt, idx) => {
    const sdtPr = getDirectChildrenByLocalName(sdt, 'sdtPr')[0];
    const sdtContent = getDirectChildrenByLocalName(sdt, 'sdtContent')[0];

    let id: string | undefined;
    let alias: string | undefined;
    let tag: string | undefined;
    let lock: string | undefined;
    let showingPlaceholder = false;
    let dataBinding: SdtInspection['dataBinding'];

    if (sdtPr) {
      const idEl = getDirectChildrenByLocalName(sdtPr, 'id')[0];
      const aliasEl = getDirectChildrenByLocalName(sdtPr, 'alias')[0];
      const tagEl = getDirectChildrenByLocalName(sdtPr, 'tag')[0];
      const lockEl = getDirectChildrenByLocalName(sdtPr, 'lock')[0];
      const plcEl = getDirectChildrenByLocalName(sdtPr, 'showingPlcHdr')[0];
      const bindEl = getDirectChildrenByLocalName(sdtPr, 'dataBinding')[0];

      id = idEl ? getXmlAttr(idEl, 'val') : undefined;
      alias = aliasEl ? getXmlAttr(aliasEl, 'val') : undefined;
      tag = tagEl ? getXmlAttr(tagEl, 'val') : undefined;
      lock = lockEl ? getXmlAttr(lockEl, 'val') : undefined;
      showingPlaceholder = Boolean(plcEl);

      if (bindEl) {
        dataBinding = {
          storeItemID: getXmlAttr(bindEl, 'storeItemID'),
          xpath: getXmlAttr(bindEl, 'xpath'),
          prefixMappings: getXmlAttr(bindEl, 'prefixMappings'),
        };
      }
    }

    const innerText = sdtContent ? extractOoxmlText(sdtContent) : '';
    const candidateStrings = [id, alias, tag, dataBinding?.storeItemID, dataBinding?.xpath].filter(
      (v): v is string => Boolean(v),
    );

    return {
      index: idx + 1,
      part: partName,
      nested: hasAncestorLocalName(sdt, 'sdt'),
      id,
      alias,
      tag,
      lock,
      showingPlaceholder,
      dataBinding,
      innerText,
      payloads: extractEmbeddedPayloads(candidateStrings),
      rawXml: formatXml(sdt),
    };
  });
}

interface ActiveComplexField {
  instrParts: string[];
  resultParts: string[];
  inResult: boolean;
  runs: XmlElement[];
}

function inspectFieldsInPart(partName: string, xml: string): FieldInspection[] {
  const doc = parseXmlDom(xml);
  if (!doc) return [];

  const fields: FieldInspection[] = [];
  let fieldCounter = 0;

  // 1. Simple fields (<w:fldSimple>)
  const simpleEls = getDescendantsByLocalName(doc, 'fldSimple');
  for (const el of simpleEls) {
    fieldCounter += 1;
    const instr = getXmlAttr(el, 'instr') ?? '';
    const innerText = extractOoxmlText(el);
    fields.push({
      index: fieldCounter,
      part: partName,
      kind: 'fldSimple',
      instr,
      innerText,
      payloads: extractEmbeddedPayloads([instr, innerText]),
      rawXml: formatXml(el),
    });
  }

  // 2. Complex fields (<w:fldChar> begin / separate / end)
  const stack: ActiveComplexField[] = [];

  function walkRuns(node: XmlNode): void {
    if (node.nodeType !== 1) return;
    const el = node as XmlElement;
    const local = getLocalName(el);

    if (local === 'r') {
      const fldCharEl = getDirectChildrenByLocalName(el, 'fldChar')[0];
      const fldCharType = fldCharEl ? getXmlAttr(fldCharEl, 'fldCharType') : undefined;

      if (fldCharType === 'begin') {
        stack.push({
          instrParts: [],
          resultParts: [],
          inResult: false,
          runs: [el],
        });
        return;
      }

      if (stack.length > 0) {
        const current = stack[stack.length - 1]!;
        for (const frame of stack) {
          if (!frame.runs.includes(el)) {
            frame.runs.push(el);
          }
        }

        if (fldCharType === 'separate') {
          current.inResult = true;
          return;
        }

        if (fldCharType === 'end') {
          const finished = stack.pop()!;
          fieldCounter += 1;
          const instr = finished.instrParts.join('').trim();
          const innerText = finished.resultParts.join('').trim();
          const rawRunsXml = finished.runs.map((r) => formatXml(r)).join('\n');
          fields.push({
            index: fieldCounter,
            part: partName,
            kind: 'fldChar',
            instr,
            innerText,
            payloads: extractEmbeddedPayloads([instr, innerText]),
            rawXml: rawRunsXml,
          });
          return;
        }

        // Collect instruction or result text inside active field
        const instrEls = getDirectChildrenByLocalName(el, 'instrText');
        const textEls = getDirectChildrenByLocalName(el, 't');

        if (!current.inResult) {
          for (const instrEl of instrEls) {
            current.instrParts.push(instrEl.textContent ?? '');
          }
          if (instrEls.length === 0) {
            for (const textEl of textEls) {
              current.instrParts.push(textEl.textContent ?? '');
            }
          }
        } else {
          for (const textEl of textEls) {
            current.resultParts.push(textEl.textContent ?? '');
          }
        }
      }
      return;
    }

    for (let i = 0; i < el.childNodes.length; i += 1) {
      const child = el.childNodes.item(i);
      if (child) walkRuns(child);
    }
  }

  if (doc.documentElement) {
    walkRuns(doc.documentElement);
  }
  return fields;
}

function inspectCustomXmlPart(path: string, bytes: Uint8Array): CustomXmlInspection {
  const { text, encoding } = decodeZipText(bytes);
  const formatted = formatXml(text);
  const doc = parseXmlDom(text);

  let rootTag = '(unparsed)';
  let rootNamespace: string | undefined;
  let storeItemID: string | undefined;
  const textCandidates: string[] = [text];

  if (doc?.documentElement) {
    rootTag = doc.documentElement.tagName;
    rootNamespace = doc.documentElement.namespaceURI ?? undefined;
    storeItemID = getXmlAttr(doc.documentElement, 'itemID', 'ds');

    // Collect attribute values and text node values for embedded payload decoding
    function walk(node: XmlNode): void {
      if (node.nodeType === 1) {
        const el = node as XmlElement;
        for (let i = 0; i < el.attributes.length; i += 1) {
          const attr = el.attributes.item(i);
          if (attr?.value) textCandidates.push(attr.value);
        }
      } else if (node.nodeType === 3 || node.nodeType === 4) {
        if (node.nodeValue) textCandidates.push(node.nodeValue);
      }
      for (let i = 0; i < node.childNodes.length; i += 1) {
        const child = node.childNodes.item(i);
        if (child) walk(child);
      }
    }
    walk(doc.documentElement);
  }

  const lower = path.toLowerCase();
  const kind: CustomXmlInspection['kind'] = lower.includes('itemprops')
    ? 'itemProps'
    : /\/item\d+\.xml$/.test(lower)
      ? 'item'
      : 'other';

  return {
    path,
    kind,
    encoding,
    rootTag,
    rootNamespace,
    storeItemID,
    decodedXml: formatted,
    payloads: extractEmbeddedPayloads(textCandidates),
  };
}

/**
 * Inspect an in-memory .docx buffer and return structured Milestone 1 diagnostics.
 */
export async function inspectDocxBuffer(
  buffer: Uint8Array,
  label = '<buffer>',
): Promise<DocxInspectionReport> {
  const zip = await JSZip.loadAsync(buffer);
  const paths = Object.keys(zip.files)
    .filter((name) => !zip.files[name]?.dir)
    .sort((a, b) => a.localeCompare(b));

  const manifest: ZipManifestEntry[] = [];
  const highlightedRels: RelEntry[] = [];
  const sdts: SdtInspection[] = [];
  const fields: FieldInspection[] = [];
  const customXmlParts: CustomXmlInspection[] = [];
  const webExtensions: WebExtensionInspection[] = [];

  for (const path of paths) {
    const entry = zip.files[path]!;
    const bytes = await entry.async('uint8array');
    const category = classifyZipEntry(path);
    const xmlEntry = isXmlPath(path);
    const decoded = xmlEntry ? decodeZipText(bytes) : undefined;

    manifest.push({
      path,
      sizeBytes: bytes.byteLength,
      category,
      sha256: sha256Hex(bytes),
      encoding: decoded?.encoding,
    });

    if (category === 'RELS' && decoded) {
      const rels = parseRelsPart(path, decoded.text);
      for (const rel of rels) {
        const typeLower = rel.type.toLowerCase();
        const targetLower = rel.target.toLowerCase();
        if (
          typeLower.includes('customxml') ||
          typeLower.includes('webextension') ||
          targetLower.includes('customxml') ||
          targetLower.includes('webextension') ||
          rel.targetMode === 'External'
        ) {
          highlightedRels.push(rel);
        }
      }
    }

    if (category === 'DOCUMENT' && decoded) {
      sdts.push(...inspectSdtsInPart(path, decoded.text));
      fields.push(...inspectFieldsInPart(path, decoded.text));
    }

    if (category === 'CUSTOM_XML' && xmlEntry) {
      customXmlParts.push(inspectCustomXmlPart(path, bytes));
    }

    if (category === 'WEBEXTENSION' && decoded) {
      const formatted = formatXml(decoded.text);
      webExtensions.push({
        path,
        encoding: decoded.encoding,
        decodedXml: formatted,
        payloads: extractEmbeddedPayloads([decoded.text]),
      });
    }
  }

  // Re-index SDTs and fields sequentially across the report
  sdts.forEach((s, i) => {
    s.index = i + 1;
  });
  fields.forEach((f, i) => {
    f.index = i + 1;
  });

  return {
    label,
    byteSize: buffer.byteLength,
    sha256: sha256Hex(buffer),
    manifest,
    highlightedRels,
    sdts,
    fields,
    customXmlParts,
    webExtensions,
  };
}

/**
 * Format a DocxInspectionReport into a clean human-readable CLI report.
 */
export function formatInspectionReport(report: DocxInspectionReport): string {
  const out: string[] = [];
  const hr = '='.repeat(80);
  const subHr = '-'.repeat(80);

  out.push(hr);
  out.push(`MCR MILESTONE 1 — DOCX / MENDELEY CITE INSPECTION REPORT`);
  out.push(hr);
  out.push(`File     : ${report.label}`);
  out.push(`Size     : ${report.byteSize} bytes`);
  out.push(`SHA-256  : ${report.sha256}`);
  out.push(`Parts    : ${report.manifest.length}`);
  out.push(`SDTs     : ${report.sdts.length}`);
  out.push(`Fields   : ${report.fields.length}`);
  out.push(`CustomXML: ${report.customXmlParts.length}`);
  out.push(`WebExts  : ${report.webExtensions.length}`);
  out.push('');

  // 1. ZIP Manifest
  out.push(`1. ZIP PACKAGE MANIFEST`);
  out.push(subHr);
  for (const item of report.manifest) {
    const tag = `[${item.category}]`.padEnd(14);
    const enc = item.encoding ? ` (${item.encoding})` : '';
    const highlight =
      item.category === 'DOCUMENT' ||
      item.category === 'CUSTOM_XML' ||
      item.category === 'RELS' ||
      item.category === 'WEBEXTENSION'
        ? '*'
        : ' ';
    out.push(
      `${highlight} ${tag} ${item.path.padEnd(46)} ${String(item.sizeBytes).padStart(8)} B${enc}`,
    );
  }
  out.push('');

  // 2. Highlighted Relationships
  out.push(`2. RELEVANT RELATIONSHIPS (.rels -> customXml / webextension / external)`);
  out.push(subHr);
  if (report.highlightedRels.length === 0) {
    out.push('  (None found)');
  } else {
    for (const rel of report.highlightedRels) {
      const ext = rel.targetMode ? ` [TargetMode=${rel.targetMode}]` : '';
      out.push(`  ${rel.sourcePart} | ${rel.id} -> ${rel.target}${ext}`);
      out.push(`    Type: ${rel.type}`);
    }
  }
  out.push('');

  // 3. Content Controls (<w:sdt>)
  out.push(`3. CONTENT CONTROLS (<w:sdt>) [${report.sdts.length}]`);
  out.push(subHr);
  if (report.sdts.length === 0) {
    out.push('  (No <w:sdt> elements found)');
  } else {
    for (const sdt of report.sdts) {
      out.push(
        `[SDT #${sdt.index}] part=${sdt.part}${sdt.nested ? ' (NESTED)' : ''}`,
      );
      out.push(`  id         : ${sdt.id ?? '(none)'}`);
      out.push(`  alias      : ${sdt.alias ?? '(none)'}`);
      out.push(`  tag        : ${sdt.tag ?? '(none)'}`);
      if (sdt.lock) out.push(`  lock       : ${sdt.lock}`);
      if (sdt.showingPlaceholder) out.push(`  placeholder: true`);
      if (sdt.dataBinding) {
        out.push(
          `  dataBinding: storeItemID=${sdt.dataBinding.storeItemID ?? ''} xpath=${sdt.dataBinding.xpath ?? ''}`,
        );
      }
      out.push(`  innerText  : ${JSON.stringify(sdt.innerText)}`);
      if (sdt.payloads.uuids.length > 0) {
        out.push(`  UUIDs      : ${sdt.payloads.uuids.join(', ')}`);
      }
      for (const blob of sdt.payloads.decodedBlobs) {
        out.push(`  Decoded (${blob.encoding}):`);
        out.push(
          blob.decoded
            .split('\n')
            .map((l) => `    ${l}`)
            .join('\n'),
        );
      }
      out.push(`  Raw XML:`);
      out.push(
        sdt.rawXml
          .split('\n')
          .map((l) => `    ${l}`)
          .join('\n'),
      );
      out.push('');
    }
  }

  // 4. Word Fields (<w:fldSimple> and <w:fldChar>)
  out.push(`4. WORD FIELDS (<w:fldSimple> & <w:fldChar>) [${report.fields.length}]`);
  out.push(subHr);
  if (report.fields.length === 0) {
    out.push('  (No <w:fldSimple> or <w:fldChar> fields found)');
  } else {
    for (const field of report.fields) {
      out.push(`[FIELD #${field.index}] kind=${field.kind} part=${field.part}`);
      out.push(`  instr    : ${field.instr || '(empty)'}`);
      out.push(`  innerText: ${JSON.stringify(field.innerText)}`);
      if (field.payloads.uuids.length > 0) {
        out.push(`  UUIDs    : ${field.payloads.uuids.join(', ')}`);
      }
      for (const blob of field.payloads.decodedBlobs) {
        out.push(`  Decoded (${blob.encoding}):`);
        out.push(
          blob.decoded
            .split('\n')
            .map((l) => `    ${l}`)
            .join('\n'),
        );
      }
      out.push(`  Raw XML:`);
      out.push(
        field.rawXml
          .split('\n')
          .map((l) => `    ${l}`)
          .join('\n'),
      );
      out.push('');
    }
  }

  // 5. Custom XML Parts
  out.push(`5. CUSTOM XML PARTS (customXml/*) [${report.customXmlParts.length}]`);
  out.push(subHr);
  if (report.customXmlParts.length === 0) {
    out.push('  (No customXml parts found)');
  } else {
    for (const part of report.customXmlParts) {
      out.push(`[${part.path}] kind=${part.kind} encoding=${part.encoding}`);
      out.push(`  rootTag      : ${part.rootTag}`);
      out.push(`  rootNamespace: ${part.rootNamespace ?? '(none)'}`);
      if (part.storeItemID) {
        out.push(`  storeItemID  : ${part.storeItemID}`);
      }
      out.push(
        `  UUIDs found  : ${part.payloads.uuids.length > 0 ? part.payloads.uuids.join(', ') : '(none)'}`,
      );
      for (const blob of part.payloads.decodedBlobs) {
        out.push(`  Decoded embedded payload (${blob.encoding}):`);
        out.push(
          blob.decoded
            .split('\n')
            .map((l) => `    ${l}`)
            .join('\n'),
        );
      }
      out.push(`  Full Decoded XML:`);
      out.push(
        part.decodedXml
          .split('\n')
          .map((l) => `    ${l}`)
          .join('\n'),
      );
      out.push('');
    }
  }

  // 6. WebExtensions (Office.js settings/state if present)
  if (report.webExtensions.length > 0) {
    out.push(`6. WORD WEBEXTENSIONS (word/webextensions/*) [${report.webExtensions.length}]`);
    out.push(subHr);
    for (const ext of report.webExtensions) {
      out.push(`[${ext.path}] encoding=${ext.encoding}`);
      if (ext.payloads.uuids.length > 0) {
        out.push(`  UUIDs: ${ext.payloads.uuids.join(', ')}`);
      }
      for (const blob of ext.payloads.decodedBlobs) {
        out.push(`  Decoded (${blob.encoding}):`);
        out.push(
          blob.decoded
            .split('\n')
            .map((l) => `    ${l}`)
            .join('\n'),
        );
      }
      out.push(`  Full Decoded XML:`);
      out.push(
        ext.decodedXml
          .split('\n')
          .map((l) => `    ${l}`)
          .join('\n'),
      );
      out.push('');
    }
  }

  return out.join('\n');
}

function parseCliArgs(argv: string[]): {
  inputPath?: string;
  outPath?: string;
  jsonPath?: string;
} {
  let inputPath: string | undefined;
  let outPath: string | undefined;
  let jsonPath: string | undefined;

  for (let i = 0; i < argv.length; i += 1) {
    const arg = argv[i]!;
    if (arg === '--out' && i + 1 < argv.length) {
      outPath = argv[++i];
    } else if (arg === '--json' && i + 1 < argv.length) {
      jsonPath = argv[++i];
    } else if (!arg.startsWith('-') && !inputPath) {
      inputPath = arg;
    }
  }

  return { inputPath, outPath, jsonPath };
}

async function main(): Promise<void> {
  const { inputPath, outPath, jsonPath } = parseCliArgs(process.argv.slice(2));
  if (!inputPath) {
    console.error(
      'Usage: npx tsx scripts/inspect-mendeley.ts <path-to.docx> [--out <report.txt>] [--json <report.json>]',
    );
    process.exit(1);
  }

  const resolvedInput = resolve(inputPath);
  let bytes: Buffer;
  try {
    bytes = await readFile(resolvedInput);
  } catch (err) {
    const message = err instanceof Error ? err.message : String(err);
    console.error(`Error reading "${resolvedInput}": ${message}`);
    process.exit(1);
  }

  const report = await inspectDocxBuffer(bytes, resolvedInput);
  const formatted = formatInspectionReport(report);

  if (outPath) {
    const resolvedOut = resolve(outPath);
    await mkdir(dirname(resolvedOut), { recursive: true });
    await writeFile(resolvedOut, formatted, 'utf8');
    console.log(`Inspection report written to ${resolvedOut}`);
  } else {
    console.log(formatted);
  }

  if (jsonPath) {
    const resolvedJson = resolve(jsonPath);
    await mkdir(dirname(resolvedJson), { recursive: true });
    await writeFile(resolvedJson, JSON.stringify(report, null, 2), 'utf8');
    console.log(`JSON report written to ${resolvedJson}`);
  }
}

const isMain =
  Boolean(process.argv[1]) &&
  pathToFileURL(resolve(process.argv[1]!)).href === import.meta.url;

if (isMain) {
  main().catch((err) => {
    console.error(err);
    process.exit(1);
  });
}
