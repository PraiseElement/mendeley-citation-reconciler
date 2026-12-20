export type CslItemType =
  | 'article-journal'
  | 'article'
  | 'article-magazine'
  | 'article-newspaper'
  | 'book'
  | 'chapter'
  | 'paper-conference'
  | 'thesis'
  | 'report'
  | 'webpage'
  | 'patent'
  | 'dataset'
  | 'manuscript'
  | 'legislation'
  | 'legal_case'
  | 'bill'
  | 'entry-encyclopedia'
  | 'motion_picture'
  | 'broadcast'
  | 'software';

export interface CslName {
  family?: string;
  given?: string;
  literal?: string;
  suffix?: string;
  'dropping-particle'?: string;
  'non-dropping-particle'?: string;
  'parse-names'?: boolean;
}

export interface CslDate {
  'date-parts'?: number[][];
  literal?: string;
  raw?: string;
}

export interface CslItemData {
  id: string;
  type: CslItemType;
  title?: string;
  author?: CslName[];
  editor?: CslName[];
  'container-title'?: string;
  'container-title-short'?: string;
  issued?: CslDate;
  DOI?: string;
  PMID?: string;
  PMCID?: string;
  ISSN?: string;
  ISBN?: string;
  URL?: string;
  volume?: string;
  issue?: string;
  page?: string;
  publisher?: string;
  'publisher-place'?: string;
  edition?: string;
  abstract?: string;
}

export type ReferenceSourceKind = 'mendeley-api' | 'ris' | 'bibtex';

export interface CanonicalReference {
  /** Canonical CSL-JSON payload ready for citeproc-js and Mendeley Cite itemData */
  csl: CslItemData;
  /** Live Mendeley Document UUID when known; null for offline records without a verified UUID */
  mendeley_uuid: string | null;
  /** Normalized lowercase bare DOI (e.g. "10.1016/j.cell.2011.02.013") for blocking/matching */
  doi: string | null;
  /** Normalized PubMed ID when available */
  pmid: string | null;
  /** Stable source record identifier (Mendeley UUID, BibTeX citation key, or RIS record ID) */
  source_record_key: string;
  /** Ingestion origin */
  source_kind: ReferenceSourceKind;
  /** Optional Mendeley Collection / Folder IDs */
  folder_ids?: string[];
  /** Optional Mendeley Private/Public Group ID */
  group_id?: string | null;
  /** Preserved raw source fields (FR-002) */
  raw_metadata?: Record<string, unknown>;
}

/**
 * Combine non-dropping particle + family surname (e.g. "Vander" + "Heiden" -> "Vander Heiden")
 * or fall back to literal name for institutional authors.
 */
export function getReferenceFullSurname(name: CslName): string {
  const particle = name['non-dropping-particle']?.trim() ?? '';
  const family = name.family?.trim() ?? '';
  if (particle && family) {
    return `${particle} ${family}`;
  }
  if (family) {
    return family;
  }
  return name.literal?.trim() ?? '';
}

/**
 * Extract the primary publication year from CSL-JSON issued date-parts (or literal/raw fallback).
 */
export function getReferenceYear(csl: CslItemData): number | null {
  const firstPart = csl.issued?.['date-parts']?.[0]?.[0];
  if (typeof firstPart === 'number' && Number.isFinite(firstPart) && firstPart > 0) {
    return Math.trunc(firstPart);
  }
  const fallbackText = csl.issued?.literal ?? csl.issued?.raw;
  if (fallbackText) {
    const match = fallbackText.match(/\b(1[0-9]{3}|20[0-9]{2}|2100)\b/);
    if (match?.[1]) {
      return Number.parseInt(match[1], 10);
    }
  }
  return null;
}
