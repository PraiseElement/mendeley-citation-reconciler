import type { CslItemData } from './csl.js';

export const MENDELEY_CITATION_TAG_PREFIX = 'MENDELEY_CITATION_v3_';
export const MENDELEY_CITATION_ID_PREFIX = 'MENDELEY_CITATION_';
export const MENDELEY_BIBLIOGRAPHY_TAG = 'MENDELEY_BIBLIOGRAPHY';
export const MENDELEY_WEBEXTENSION_STORE_ID = 'wa104382081';
export const MENDELEY_WEBEXTENSION_VERSION = '1.55.1.0';

export interface MendeleyCiteManualOverride {
  isManuallyOverridden: boolean;
  citeprocText: string;
  manualOverrideText: string;
}

export interface MendeleyCiteCitationItem {
  id: string;
  itemData: CslItemData;
  isTemporary: boolean;
  displayAs?: 'original' | 'composite' | string;
  label?: string;
  locator?: string;
  'suppress-author'?: boolean;
  composite?: boolean;
  'author-only'?: boolean;
  prefix?: string;
  suffix?: string;
}

export interface MendeleyCiteTagPayload {
  citationID: string;
  properties: {
    noteIndex: number;
    mode?: 'composite' | string;
  };
  isEdited: boolean;
  manualOverride: MendeleyCiteManualOverride;
  citationItems: MendeleyCiteCitationItem[];
}

export interface MendeleyCiteWebExtensionEntry {
  citationID: string;
  properties: {
    noteIndex: number;
    mode?: 'composite' | string;
  };
  isEdited: boolean;
  manualOverride: MendeleyCiteManualOverride;
  citationTag: string;
  citationItems: MendeleyCiteCitationItem[];
}

export interface MendeleyCiteStyleDescriptor {
  id: string;
  title: string;
  format: 'author-date' | 'numeric' | 'note' | string;
  defaultLocale: string | null;
  isLocaleCodeValid: boolean;
}

/**
 * Browser- and WebView2-safe UTF-8 to Base64 encoder (no Node Buffer).
 */
export function encodeUtf8Base64(text: string): string {
  const bytes = new TextEncoder().encode(text);
  let binary = '';
  const chunkSize = 0x8000;
  for (let i = 0; i < bytes.length; i += chunkSize) {
    const chunk = bytes.subarray(i, i + chunkSize);
    binary += String.fromCharCode(...chunk);
  }
  return btoa(binary);
}

/**
 * Browser- and WebView2-safe Base64 to UTF-8 decoder (no Node Buffer).
 */
export function decodeUtf8Base64(base64: string): string {
  const binary = atob(base64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i += 1) {
    bytes[i] = binary.charCodeAt(i);
  }
  return new TextDecoder('utf-8').decode(bytes);
}

/**
 * Decode a Mendeley Cite v3 `<w:tag w:val="MENDELEY_CITATION_v3_..."/>` string.
 * Returns null if the tag does not carry valid Mendeley v3 JSON.
 */
export function decodeMendeleyCitationTag(tagValue: string): MendeleyCiteTagPayload | null {
  if (!tagValue.startsWith(MENDELEY_CITATION_TAG_PREFIX)) {
    return null;
  }
  const encoded = tagValue.slice(MENDELEY_CITATION_TAG_PREFIX.length).trim();
  if (!encoded) {
    return null;
  }
  try {
    const jsonText = decodeUtf8Base64(encoded);
    const parsed: unknown = JSON.parse(jsonText);
    if (
      typeof parsed !== 'object' ||
      parsed === null ||
      typeof (parsed as MendeleyCiteTagPayload).citationID !== 'string' ||
      !Array.isArray((parsed as MendeleyCiteTagPayload).citationItems)
    ) {
      return null;
    }
    return parsed as MendeleyCiteTagPayload;
  } catch {
    return null;
  }
}

/**
 * Encode a MendeleyCiteTagPayload into a `MENDELEY_CITATION_v3_<base64>` tag string.
 */
export function encodeMendeleyCitationTag(payload: MendeleyCiteTagPayload): string {
  return `${MENDELEY_CITATION_TAG_PREFIX}${encodeUtf8Base64(JSON.stringify(payload))}`;
}
