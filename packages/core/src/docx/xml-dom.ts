import {
  DOMParser,
  XMLSerializer,
  type Document as XmlDocument,
  type Element as XmlElement,
  type Node as XmlNode,
} from '@xmldom/xmldom';

export type { XmlDocument, XmlElement, XmlNode };

export class DocxParseError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'DocxParseError';
  }
}

export interface DecodedXmlBytes {
  text: string;
  encoding: 'utf-8' | 'utf-16le' | 'utf-16be';
}

/**
 * BOM-aware UTF-8/UTF-16 byte decoder safe for browser and WebView2.
 */
export function decodeXmlBytes(bytes: Uint8Array): DecodedXmlBytes {
  if (bytes.length >= 2 && bytes[0] === 0xff && bytes[1] === 0xfe) {
    return {
      text: new TextDecoder('utf-16le').decode(bytes).replace(/^\uFEFF/, ''),
      encoding: 'utf-16le',
    };
  }
  if (bytes.length >= 2 && bytes[0] === 0xfe && bytes[1] === 0xff) {
    return {
      text: new TextDecoder('utf-16be').decode(bytes).replace(/^\uFEFF/, ''),
      encoding: 'utf-16be',
    };
  }
  if (bytes.length >= 3 && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) {
    return {
      text: new TextDecoder('utf-8').decode(bytes).replace(/^\uFEFF/, ''),
      encoding: 'utf-8',
    };
  }
  return {
    text: new TextDecoder('utf-8').decode(bytes).replace(/^\uFEFF/, ''),
    encoding: 'utf-8',
  };
}

/**
 * Compute SHA-256 hex checksum using Web Crypto API (browser & WebView2 safe).
 */
export async function computeSha256Hex(bytes: Uint8Array): Promise<string> {
  const cryptoApi = globalThis.crypto;
  if (!cryptoApi?.subtle) {
    throw new DocxParseError('Web Crypto API (crypto.subtle) is unavailable for SHA-256.');
  }
  const digest = await cryptoApi.subtle.digest('SHA-256', new Uint8Array(bytes));
  const out = new Uint8Array(digest);
  let hex = '';
  for (let i = 0; i < out.length; i += 1) {
    hex += out[i]!.toString(16).padStart(2, '0');
  }
  return hex;
}

/**
 * Parse an OOXML string into an xmldom Document. Throws DocxParseError on fatal error.
 */
export function parseXmlDocument(xml: string): XmlDocument {
  let fatalMessage: string | null = null;
  const parser = new DOMParser({
    onError: (level, message) => {
      if (level === 'error' || level === 'fatalError') {
        fatalMessage = `${level}: ${message}`;
      }
    },
  });

  const doc = parser.parseFromString(xml, 'text/xml');
  if (fatalMessage || !doc?.documentElement) {
    throw new DocxParseError(
      fatalMessage ?? 'Failed to parse OOXML document: missing root element.',
    );
  }
  return doc;
}

/**
 * Serialize an xmldom Document back to XML string.
 */
export function serializeXmlDocument(doc: XmlDocument): string {
  return new XMLSerializer().serializeToString(doc);
}

/**
 * Extract the local name of an XML Element node (without namespace prefix).
 */
export function getLocalName(node: XmlNode | null | undefined): string {
  if (!node || node.nodeType !== 1) return '';
  const el = node as XmlElement;
  const name = el.localName || el.tagName;
  const idx = name.indexOf(':');
  return idx === -1 ? name : name.slice(idx + 1);
}

/**
 * Read an XML attribute checking preferred prefix, unprefixed name, and local name fallback.
 */
export function getAttr(
  el: XmlElement,
  localName: string,
  preferredPrefix = 'w',
): string | undefined {
  const prefixed = `${preferredPrefix}:${localName}`;
  if (el.hasAttribute(prefixed)) {
    return el.getAttribute(prefixed) ?? undefined;
  }
  if (el.hasAttribute(localName)) {
    return el.getAttribute(localName) ?? undefined;
  }
  for (let i = 0; i < el.attributes.length; i += 1) {
    const attr = el.attributes.item(i);
    if (!attr) continue;
    const idx = attr.name.indexOf(':');
    const attrLocal = idx === -1 ? attr.name : attr.name.slice(idx + 1);
    if (attrLocal === localName) {
      return attr.value;
    }
  }
  return undefined;
}

/**
 * Return direct child element nodes matching a local name.
 */
export function getDirectChildren(parent: XmlElement, localName: string): XmlElement[] {
  const out: XmlElement[] = [];
  for (let i = 0; i < parent.childNodes.length; i += 1) {
    const child = parent.childNodes.item(i);
    if (child && child.nodeType === 1 && getLocalName(child) === localName) {
      out.push(child as XmlElement);
    }
  }
  return out;
}

/**
 * Walk ancestor element nodes and test predicate.
 */
export function hasAncestorWithTag(
  node: XmlNode,
  predicate: (el: XmlElement, localName: string) => boolean,
): boolean {
  let curr = node.parentNode;
  while (curr) {
    if (curr.nodeType === 1) {
      const el = curr as XmlElement;
      if (predicate(el, getLocalName(el))) {
        return true;
      }
    }
    curr = curr.parentNode;
  }
  return false;
}

/**
 * Return whether an XML element is a specific tag (checks localName and optional prefix).
 */
export function isTag(el: XmlNode | null | undefined, localName: string, prefix?: string): el is XmlElement {
  if (!el || el.nodeType !== 1) return false;
  const elem = el as XmlElement;
  if (getLocalName(elem) !== localName) return false;
  if (!prefix) return true;
  if (elem.prefix) return elem.prefix === prefix;
  return elem.tagName.startsWith(`${prefix}:`);
}
