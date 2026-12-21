export interface MinedBibliographyEntry {
  entryIndex: number;
  paragraphIndex: number;
  rawText: string;
  authors: Array<{ surname: string; initials?: string }>;
  firstAuthorSurname: string;
  normalizedFirstSurname: string;
  hasEtAlOrEllipsis: boolean;
  year: number | null;
  yearSuffix: string;
  title: string | null;
  journal: string | null;
  doi: string | null;
}

export type CitationStyleMode =
  | 'parenthetical'
  | 'narrative'
  | 'suppress-author'
  | 'embedded-parenthetical';

export interface ExtractedCitationItem {
  rawItemText: string;
  firstAuthorSurname: string;
  coAuthorSurnames: string[];
  hasEtAl: boolean;
  year: number;
  yearSuffix: string;
  prefix?: string;
  locatorLabel?: string;
  locator?: string;
  /** Enrichment populated by cross-linking against the manuscript's plain-text References section */
  enrichment?: {
    bibliographyEntryIndex: number;
    title: string | null;
    journal: string | null;
    doi: string | null;
  };
  /** True if >1 manuscript bibliography entries matched this author-year signature ambiguously */
  bibliographyCollision?: boolean;
}

export interface ExtractedCitationOccurrence {
  occurrenceId: string;
  paragraphIndex: number;
  xmlPart: string;
  containerKind: 'body' | 'table-cell';
  startOffset: number;
  endOffset: number;
  rawText: string;
  contextSnippet: string;
  mode: CitationStyleMode;
  items: ExtractedCitationItem[];
  dedupGroupKey: string;
}

export interface ManuscriptExtractionResult {
  sha256: string;
  contentSha256: string;
  totalParagraphs: number;
  existingSmartCitationCount: number;
  hasExistingSmartBibliography: boolean;
  bibliographyHeadingParagraphIndex: number | null;
  protectedBibliographyParagraphIndices: number[];
  minedBibliography: MinedBibliographyEntry[];
  occurrences: ExtractedCitationOccurrence[];
}
