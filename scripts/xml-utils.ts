import { createHash } from 'node:crypto';
import {
  DOMParser,
  XMLSerializer,
  type Comment as XmlComment,
  type Document as XmlDocument,
  type Element as XmlElement,
  type Node as XmlNode,
  type ProcessingInstruction as XmlProcessingInstruction,
} from '@xmldom/xmldom';

export interface DecodedText {
  text: string;
  encoding: 'utf-16le' | 'utf-16be' | 'utf-8';
}

export interface EmbeddedPayloads {
  uuids: string[];
  decodedBlobs: Array<{
    encoding: 'json' | 'uri-json' | 'base64-json' | 'base64-xml';
    rawSnippet: string;
    decoded: string;
  }>;
}

const UUID_REGEX = /\b[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}\b/gi;

/**
 * Compute SHA-256 hex digest for a binary buffer.
 */
export function sha256Hex(bytes: Uint8Array): string {
  return createHash('sha256').update(bytes).digest('hex');
}

/**
 * Decode ZIP entry bytes with BOM detection so UTF-16LE/UTF-16BE customXml parts
 * written by Microsoft Word are never corrupted.
 */
export function decodeZipText(bytes: Uint8Array): DecodedText {
  if (bytes.length >= 2 && bytes[0] === 0xff && bytes[1] === 0xfe) {
    const decoder = new TextDecoder('utf-16le');
    const text = decoder.decode(bytes).replace(/^\uFEFF/, '');
    return { text, encoding: 'utf-16le' };
  }

  if (bytes.length >= 2 && bytes[0] === 0xfe && bytes[1] === 0xff) {
    const decoder = new TextDecoder('utf-16be');
    const text = decoder.decode(bytes).replace(/^\uFEFF/, '');
    return { text, encoding: 'utf-16be' };
  }

  if (bytes.length >= 3 && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) {
    const decoder = new TextDecoder('utf-8');
    const text = decoder.decode(bytes).replace(/^\uFEFF/, '');
    return { text, encoding: 'utf-8' };
  }

  // Heuristic check for UTF-16LE without BOM (ASCII XML starts with '<\0')
  if (
    bytes.length >= 4 &&
    bytes[1] === 0x00 &&
    bytes[3] === 0x00 &&
    (bytes[0] === 0x3c || bytes[0] === 0x20)
  ) {
    const decoder = new TextDecoder('utf-16le');
    return { text: decoder.decode(bytes).replace(/^\uFEFF/, ''), encoding: 'utf-16le' };
  }

  const decoder = new TextDecoder('utf-8');
  return { text: decoder.decode(bytes).replace(/^\uFEFF/, ''), encoding: 'utf-8' };
}

/**
 * Check whether an archive entry path should be treated as XML/text.
 */
export function isXmlPath(path: string): boolean {
  const lower = path.toLowerCase();
  return lower.endsWith('.xml') || lower.endsWith('.rels');
}

/**
 * Parse an XML string into an xmldom Document. Returns null on parse error.
 */
export function parseXmlDom(xml: string): XmlDocument | null {
  try {
    let hadError = false;
    const parser = new DOMParser({
      onError: () => {
        hadError = true;
      },
    });
    const doc = parser.parseFromString(xml, 'text/xml');
    if (hadError || !doc || !doc.documentElement) {
      return null;
    }
    return doc;
  } catch {
    return null;
  }
}

/**
 * Serialize an xmldom Node to XML string.
 */
export function serializeNode(node: XmlNode): string {
  const serializer = new XMLSerializer();
  return serializer.serializeToString(node);
}

/**
 * Pretty-format a Node or XML string with deterministic 2-space indentation
 * while preserving text node contents intact.
 */
export function formatXml(input: string | XmlNode): string {
  let rootNode: XmlNode | null = null;

  if (typeof input === 'string') {
    const doc = parseXmlDom(input);
    if (!doc) {
      return formatXmlFallback(input);
    }
    rootNode = doc;
  } else {
    rootNode = input;
  }

  const lines: string[] = [];

  function hasOnlySimpleTextOrEmpty(el: XmlElement): boolean {
    let hasElementChild = false;
    for (let i = 0; i < el.childNodes.length; i += 1) {
      const child = el.childNodes.item(i);
      if (child && child.nodeType === 1) {
        hasElementChild = true;
        break;
      }
    }
    return !hasElementChild;
  }

  function renderAttrs(el: XmlElement): string {
    return Array.from({ length: el.attributes.length }, (_, idx) => {
      const attr = el.attributes.item(idx);
      return attr ? ` ${attr.name}="${escapeXmlAttr(attr.value)}"` : '';
    }).join('');
  }

  function renderInlineLeafChildren(el: XmlElement): string {
    let inner = '';
    for (let i = 0; i < el.childNodes.length; i += 1) {
      const child = el.childNodes.item(i);
      if (!child) continue;
      if (child.nodeType === 3) {
        inner += escapeXmlText(child.nodeValue ?? '');
      } else if (child.nodeType === 4) {
        inner += `<![CDATA[${child.nodeValue ?? ''}]]>`;
      } else if (child.nodeType === 8) {
        inner += `<!--${(child as XmlComment).data}-->`;
      }
    }
    return inner;
  }

  function renderNode(node: XmlNode, depth: number): void {
    const indent = '  '.repeat(depth);

    switch (node.nodeType) {
      case 9: {
        // Document node
        for (let i = 0; i < node.childNodes.length; i += 1) {
          const child = node.childNodes.item(i);
          if (child) {
            renderNode(child, 0);
          }
        }
        break;
      }
      case 7: {
        // Processing instruction (e.g. <?xml ...?>)
        const pi = node as XmlProcessingInstruction;
        lines.push(`${indent}<?${pi.target} ${pi.data}?>`);
        break;
      }
      case 8: {
        // Comment
        const comment = node as XmlComment;
        lines.push(`${indent}<!--${comment.data}-->`);
        break;
      }
      case 1: {
        // Element
        const el = node as XmlElement;
        const attrs = renderAttrs(el);
        if (hasOnlySimpleTextOrEmpty(el)) {
          const inner = renderInlineLeafChildren(el);
          if (inner === '') {
            lines.push(`${indent}<${el.tagName}${attrs}/>`);
          } else {
            lines.push(`${indent}<${el.tagName}${attrs}>${inner}</${el.tagName}>`);
          }
          break;
        }

        lines.push(`${indent}<${el.tagName}${attrs}>`);
        for (let i = 0; i < el.childNodes.length; i += 1) {
          const child = el.childNodes.item(i);
          if (child) {
            renderNode(child, depth + 1);
          }
        }
        lines.push(`${indent}</${el.tagName}>`);
        break;
      }
      case 3: {
        // Text node inside mixed content
        const text = node.nodeValue ?? '';
        if (text.trim().length > 0) {
          lines.push(`${indent}${escapeXmlText(text)}`);
        }
        break;
      }
      case 4: {
        // CDATA section
        lines.push(`${indent}<![CDATA[${node.nodeValue ?? ''}]]>`);
        break;
      }
      default:
        break;
    }
  }

  renderNode(rootNode, 0);
  return lines.join('\n');
}

function escapeXmlAttr(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/"/g, '&quot;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

function escapeXmlText(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

function formatXmlFallback(xml: string): string {
  return xml
    .replace(/>\s*</g, '>\n<')
    .split('\n')
    .map((line) => line.trimEnd())
    .join('\n');
}

/**
 * Get the local name of an Element (stripping namespace prefix).
 */
export function getLocalName(node: XmlNode | null): string {
  if (!node || node.nodeType !== 1) return '';
  const el = node as XmlElement;
  if (el.localName) return el.localName;
  const parts = el.tagName.split(':');
  return parts[parts.length - 1] ?? el.tagName;
}

/**
 * Get attribute value checking exact name, prefixed forms, or local attribute name.
 */
export function getXmlAttr(el: XmlElement, localAttrName: string, preferredPrefix = 'w'): string | undefined {
  if (el.hasAttribute(`${preferredPrefix}:${localAttrName}`)) {
    return el.getAttribute(`${preferredPrefix}:${localAttrName}`) ?? undefined;
  }
  if (el.hasAttribute(localAttrName)) {
    return el.getAttribute(localAttrName) ?? undefined;
  }
  for (let i = 0; i < el.attributes.length; i += 1) {
    const attr = el.attributes.item(i);
    if (!attr) continue;
    const parts = attr.name.split(':');
    const local = parts[parts.length - 1];
    if (local === localAttrName) {
      return attr.value;
    }
  }
  return undefined;
}

/**
 * Find direct child elements matching a local name.
 */
export function getDirectChildrenByLocalName(parent: XmlElement, localName: string): XmlElement[] {
  const result: XmlElement[] = [];
  for (let i = 0; i < parent.childNodes.length; i += 1) {
    const child = parent.childNodes.item(i);
    if (child && child.nodeType === 1 && getLocalName(child) === localName) {
      result.push(child as XmlElement);
    }
  }
  return result;
}

/**
 * Find all descendant elements matching a local name in document order.
 */
export function getDescendantsByLocalName(root: XmlNode, localName: string): XmlElement[] {
  const result: XmlElement[] = [];
  function walk(node: XmlNode): void {
    for (let i = 0; i < node.childNodes.length; i += 1) {
      const child = node.childNodes.item(i);
      if (!child) continue;
      if (child.nodeType === 1) {
        if (getLocalName(child) === localName) {
          result.push(child as XmlElement);
        }
        walk(child);
      }
    }
  }
  walk(root);
  return result;
}

/**
 * Extract readable visible text from an OOXML container (e.g., w:sdtContent or w:fldSimple),
 * preserving paragraph breaks, tabs, and line breaks.
 */
export function extractOoxmlText(root: XmlNode): string {
  const parts: string[] = [];

  function walk(node: XmlNode): void {
    if (node.nodeType !== 1) return;
    const el = node as XmlElement;
    const local = getLocalName(el);

    if (local === 't' || local === 'delText') {
      parts.push(el.textContent ?? '');
      return;
    }
    if (local === 'tab') {
      parts.push('\t');
      return;
    }
    if (local === 'br' || local === 'cr') {
      parts.push('\n');
      return;
    }
    if (local === 'instrText' || local === 'sdtPr') {
      return;
    }

    for (let i = 0; i < el.childNodes.length; i += 1) {
      const child = el.childNodes.item(i);
      if (child) walk(child);
    }

    if (local === 'p' && parts.length > 0 && !parts[parts.length - 1]?.endsWith('\n')) {
      parts.push('\n');
    }
  }

  walk(root);
  return parts.join('').replace(/\n+$/, '');
}

/**
 * Extract UUIDs and any raw, URI-encoded, or Base64-encoded JSON/XML payloads
 * embedded inside attribute values, field instructions, or customXml parts.
 */
export function extractEmbeddedPayloads(texts: string[]): EmbeddedPayloads {
  const uuidSet = new Set<string>();
  const seenDecoded = new Set<string>();
  const decodedBlobs: EmbeddedPayloads['decodedBlobs'] = [];

  function collectUuids(str: string): void {
    const matches = str.match(UUID_REGEX);
    if (matches) {
      for (const m of matches) {
        uuidSet.add(m.toLowerCase());
      }
    }
  }

  function tryRecordJson(
    candidate: string,
    encoding: 'json' | 'uri-json' | 'base64-json',
    rawSnippet: string,
  ): boolean {
    const trimmed = candidate.trim();
    if (!(trimmed.startsWith('{') || trimmed.startsWith('['))) {
      return false;
    }
    try {
      const parsed: unknown = JSON.parse(trimmed);
      if (typeof parsed !== 'object' || parsed === null) {
        return false;
      }
      const pretty = JSON.stringify(parsed, null, 2);
      collectUuids(pretty);
      if (!seenDecoded.has(pretty)) {
        seenDecoded.add(pretty);
        decodedBlobs.push({
          encoding,
          rawSnippet: rawSnippet.slice(0, 120),
          decoded: pretty,
        });
      }
      return true;
    } catch {
      return false;
    }
  }

  function scanCandidate(raw: string): void {
    const trimmed = raw.trim();
    if (!trimmed) return;

    collectUuids(trimmed);

    // 1. Direct JSON object/array or JSON substring inside field instruction
    if (tryRecordJson(trimmed, 'json', trimmed)) {
      return;
    }
    const firstBrace = trimmed.indexOf('{');
    const lastBrace = trimmed.lastIndexOf('}');
    if (firstBrace !== -1 && lastBrace > firstBrace) {
      tryRecordJson(trimmed.slice(firstBrace, lastBrace + 1), 'json', trimmed);
    }

    // 2. URI-encoded JSON (e.g. %7B%22...%22%7D)
    if (trimmed.includes('%7B') || trimmed.includes('%5B') || trimmed.includes('%22')) {
      try {
        const uriDecoded = decodeURIComponent(trimmed);
        if (uriDecoded !== trimmed) {
          collectUuids(uriDecoded);
          tryRecordJson(uriDecoded, 'uri-json', trimmed);
        }
      } catch {
        // Ignore invalid URI sequences
      }
    }

    // 3. Base64-encoded UTF-8 JSON or XML strings
    const b64Tokens = trimmed.match(/[A-Za-z0-9+/]{24,}={0,2}/g) ?? [];
    for (const token of b64Tokens) {
      if (token.length % 4 !== 0) continue;
      try {
        const decodedBytes = Buffer.from(token, 'base64');
        const decodedStr = decodedBytes.toString('utf8').trim();
        if (!decodedStr || decodedStr.includes('\uFFFD')) continue;
        collectUuids(decodedStr);

        if (tryRecordJson(decodedStr, 'base64-json', token)) {
          continue;
        }
        if (decodedStr.startsWith('<') && decodedStr.endsWith('>') && decodedStr.includes('</')) {
          const formatted = formatXml(decodedStr);
          if (!seenDecoded.has(formatted)) {
            seenDecoded.add(formatted);
            decodedBlobs.push({
              encoding: 'base64-xml',
              rawSnippet: token.slice(0, 120),
              decoded: formatted,
            });
          }
        }
      } catch {
        // Ignore non-base64 tokens
      }
    }
  }

  for (const text of texts) {
    scanCandidate(text);
  }

  return {
    uuids: Array.from(uuidSet),
    decodedBlobs,
  };
}
