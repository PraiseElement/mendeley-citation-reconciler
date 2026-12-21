import type { IndexedParagraph } from '../docx/index.js';
import { normalizeDoi } from '../schema/index.js';
import type { ExtractedCitationItem, MinedBibliographyEntry } from './types.js';

const BIB_HEADING_REGEX =
  /^\s*(?:(?:section|chapter)\s+)?(?:(?:\d+(?:\.\d+)*|[IVX]+)\.?\s+)?(?:references(?:\s*(?:&|and|\/)\s*bibliography)?|bibliography(?:\s*(?:&|and|\/)\s*references)?|works\s+cited|literature\s+cited|reference\s+list|list\s+of\s+references)(?:\s*\([^)]{1,30}\))?\s*:?\s*$/i;

const POST_BIB_HEADING_REGEX =
  /^\s*(?:(?:\d+|[IVX]+)\.?\s+)?(?:appendix|appendices|supplementary\s+(?:material|information|data)|acknowledg(?:e)?ments|author\s+contributions|conflict(?:s)?\s+of\s+interest|funding|tables|figure\s+legends)\b/i;

const DOI_IN_TEXT_REGEX = /\b(10\.\d{4,9}\/[-._;()/:A-Z0-9]+)/i;

export function normalizeSurnameForKey(surname: string): string {
  return surname
    .normalize('NFD')
    .replace(/\p{M}/gu, '')
    .toLowerCase()
    .replace(/[’']/g, "'")
    .replace(/\s+/g, ' ')
    .trim();
}

function parseBibAuthors(authorBlock: string): {
  authors: Array<{ surname: string; initials?: string }>;
  hasEtAlOrEllipsis: boolean;
} {
  const cleaned = authorBlock.trim().replace(/[.,;:\s]+$/, '');
  if (!cleaned) {
    return { authors: [], hasEtAlOrEllipsis: false };
  }

  const hasEtAlOrEllipsis = /(?:\bet\s+al\.?|…|\.\.\.)/i.test(cleaned);
  const withoutEtAl = cleaned
    .replace(/,?\s*(?:\bet\s+al\.?|…|\.\.\.)/gi, ' ')
    .replace(/\s+/g, ' ')
    .trim();

  // Pattern 1: APA / Harvard ("Surname, I. I., & Surname2, J. K.")
  const apaPattern =
    /([\p{L}][\p{L}'’\-]*(?:\s+(?:van\s+der|van\s+den|van\s+de|von\s+der|de\s+la|van|von|vander|de|del|della|di|du|da|dos|das|la|le|st\.?)[\s]+[\p{L}][\p{L}'’\-]*|\s+[\p{L}][\p{L}'’\-]*)?)\s*,\s*((?:[\p{Lu}]\.\s*-?)+|[\p{Lu}]{1,3}\.?)(?=\s*(?:,|&|\band\b|$))/gu;

  const apaMatches: Array<{ surname: string; initials?: string }> = [];
  for (const m of withoutEtAl.matchAll(apaPattern)) {
    const surname = (m[1] ?? '').trim();
    const initials = (m[2] ?? '').trim();
    if (surname) {
      apaMatches.push({ surname, initials });
    }
  }
  if (apaMatches.length > 0) {
    return { authors: apaMatches, hasEtAlOrEllipsis };
  }

  // Pattern 2: Vancouver ("Hanahan D, Weinberg RA" or "Vander Heiden MG, Cantley LC")
  const vancouverParts = withoutEtAl.split(/\s*,\s*|\s+&\s+|\s+\band\b\s+/i);
  const vancouverMatches: Array<{ surname: string; initials?: string }> = [];
  for (const part of vancouverParts) {
    const vm = part.trim().match(/^(.+?)\s+([\p{Lu}]{1,4})$/u);
    if (vm?.[1] && vm[2]) {
      vancouverMatches.push({ surname: vm[1].trim(), initials: vm[2].trim() });
    }
  }
  if (vancouverMatches.length > 0) {
    return { authors: vancouverMatches, hasEtAlOrEllipsis };
  }

  // Pattern 3: Institutional / single author fallback (e.g., "World Health Organization")
  return {
    authors: [{ surname: withoutEtAl }],
    hasEtAlOrEllipsis,
  };
}

function cleanTitle(raw: string): string | null {
  const trimmed = raw
    .trim()
    .replace(/^[.\s]+/, '')
    .replace(/[.\s]+$/, '')
    .trim();
  return trimmed.length >= 2 ? trimmed : null;
}

function cleanJournal(raw: string): string | null {
  const trimmed = raw
    .trim()
    .replace(/^[.\s,]+/, '')
    .replace(/[,.;:\s]+$/, '')
    .trim();
  return trimmed.length >= 2 ? trimmed : null;
}

/**
 * Parse a single plain-text bibliography paragraph into structured metadata,
 * leveraging `<w:i/>` italic spans from the OOXML run index when available.
 */
export function parseBibliographyParagraph(
  para: IndexedParagraph,
  entryIndex: number,
): MinedBibliographyEntry | null {
  const rawFull = para.fullText.trim();
  if (rawFull.length < 15) return null;

  // Compute offset shift from stripping leading whitespace + optional list number ("1.", "[1]", "(1)")
  const leadingWsLen = para.fullText.length - para.fullText.trimStart().length;
  const trimmedLeading = para.fullText.trimStart();
  const listPrefixMatch = trimmedLeading.match(/^(?:\[\d+\]|\(\d+\)|\d+\.)\s+/);
  const prefixOffset = leadingWsLen + (listPrefixMatch?.[0].length ?? 0);
  const text = para.fullText.slice(prefixOffset).trimEnd();
  if (text.length < 15) return null;

  // Extract DOI
  const doiMatch = text.match(DOI_IN_TEXT_REGEX);
  const doiInfo = doiMatch?.[1] ? normalizeDoi(doiMatch[1]) : null;

  // Extract year + suffix & locate author block boundary
  let year: number | null = null;
  let yearSuffix = '';
  let authorEnd = -1;
  let afterYearOffset = -1;

  const apaYearMatch = text.match(/\((1[89]\d{2}|20\d{2}|2100)([a-z])?(?:,\s*[A-Za-z]+\s*\d{0,2})?\)/);
  if (apaYearMatch && apaYearMatch.index !== undefined && apaYearMatch.index > 0) {
    year = Number.parseInt(apaYearMatch[1]!, 10);
    yearSuffix = (apaYearMatch[2] ?? '').toLowerCase();
    authorEnd = apaYearMatch.index;
    afterYearOffset = apaYearMatch.index + apaYearMatch[0].length;
  } else {
    const standaloneYear = text.match(/\b(1[89]\d{2}|20\d{2}|2100)([a-z])?\b/);
    if (standaloneYear && standaloneYear.index !== undefined) {
      year = Number.parseInt(standaloneYear[1]!, 10);
      yearSuffix = (standaloneYear[2] ?? '').toLowerCase();
      if (standaloneYear.index > 10) {
        const firstPeriod = text.indexOf('. ');
        if (firstPeriod !== -1 && firstPeriod < standaloneYear.index) {
          authorEnd = firstPeriod;
          afterYearOffset = firstPeriod + 2;
        }
      }
    }
  }

  const authorBlock = authorEnd > 0 ? text.slice(0, authorEnd) : text.split('. ')[0] ?? '';
  const { authors, hasEtAlOrEllipsis } = parseBibAuthors(authorBlock);
  const firstAuthorSurname = authors[0]?.surname ?? '';
  if (!firstAuthorSurname) return null;

  let title: string | null = null;
  let journal: string | null = null;

  const remainderStartInText =
    afterYearOffset !== -1
      ? afterYearOffset
      : Math.min(text.length, (text.indexOf('. ') === -1 ? 0 : text.indexOf('. ') + 2));
  const remainderRaw = text.slice(remainderStartInText).replace(/^[.\s]+/, '');
  const remainderAbsStart =
    prefixOffset +
    remainderStartInText +
    (text.slice(remainderStartInText).length - remainderRaw.length);

  // Use italic spans inside remainder to cleanly split Title and Journal in APA/Harvard
  const candidateItalic = para.italicSpans.find((span) => {
    const spanText = span.text.trim();
    return (
      span.start >= remainderAbsStart + 3 &&
      spanText.length >= 2 &&
      !/^[\d\s,;:()–\-]+$/.test(spanText) &&
      !/^et\s+al\.?$/i.test(spanText)
    );
  });

  if (candidateItalic) {
    const titleSlice = para.fullText.slice(remainderAbsStart, candidateItalic.start);
    title = cleanTitle(titleSlice);
    journal = cleanJournal(candidateItalic.text);
  } else {
    // Plain-text fallback without italics
    const withoutDoi = remainderRaw
      .replace(/https?:\/\/\S+/gi, '')
      .replace(/\bdoi:\s*\S+/gi, '')
      .trim();
    const segments = withoutDoi.split(/\.\s+/);
    if (segments[0]) {
      title = cleanTitle(segments[0]);
    }
    if (segments[1]) {
      // Strip trailing volume/issue/page info from journal segment
      const journalPart = segments[1]
        .replace(/,\s*\d+.*$/, '')
        .replace(/;\s*\d+.*$/, '')
        .replace(/\.\s*\d{4}.*$/, '')
        .trim();
      journal = cleanJournal(journalPart);
    }
  }

  return {
    entryIndex,
    paragraphIndex: para.paragraphIndex,
    rawText: text.trim(),
    authors,
    firstAuthorSurname,
    normalizedFirstSurname: normalizeSurnameForKey(firstAuthorSurname),
    hasEtAlOrEllipsis,
    year,
    yearSuffix,
    title,
    journal,
    doi: doiInfo?.lowercase ?? null,
  };
}

export interface BibliographyMiningResult {
  headingParagraphIndex: number | null;
  protectedParagraphIndices: number[];
  entries: MinedBibliographyEntry[];
}

/**
 * Locate the manuscript's References / Bibliography section, mark its paragraphs as
 * protected from in-text citation replacement, and mine structured entries for enrichment.
 */
export function mineManuscriptBibliography(
  paragraphs: IndexedParagraph[],
): BibliographyMiningResult {
  let headingIdx: number | null = null;

  for (const para of paragraphs) {
    if (para.isInsideSmartBibliographySdt) {
      continue;
    }
    const text = para.fullText.trim();
    if (text.length > 0 && text.length < 60 && BIB_HEADING_REGEX.test(text)) {
      headingIdx = para.paragraphIndex;
    }
  }

  const protectedParagraphIndices: number[] = [];
  const entries: MinedBibliographyEntry[] = [];

  if (headingIdx !== null) {
    const headingPara = paragraphs[headingIdx];
    if (headingPara) {
      protectedParagraphIndices.push(headingPara.paragraphIndex);
      headingPara.protectedRanges.push({
        start: 0,
        end: headingPara.fullText.length,
        reason: 'bibliography-section',
        detail: 'references-heading',
      });
    }

    for (let i = headingIdx + 1; i < paragraphs.length; i += 1) {
      const para = paragraphs[i]!;
      const text = para.fullText.trim();
      if (!text) continue;

      if (
        text.length < 80 &&
        POST_BIB_HEADING_REGEX.test(text) &&
        !/\((?:19|20)\d{2}/.test(text)
      ) {
        break;
      }

      protectedParagraphIndices.push(para.paragraphIndex);
      para.protectedRanges.push({
        start: 0,
        end: para.fullText.length,
        reason: 'bibliography-section',
        detail: 'references-entry',
      });

      const parsed = parseBibliographyParagraph(para, entries.length);
      if (parsed) {
        entries.push(parsed);
      }
    }
  }

  return {
    headingParagraphIndex: headingIdx,
    protectedParagraphIndices,
    entries,
  };
}

/**
 * Cross-link an extracted in-text citation item against mined plain-text bibliography entries.
 * Populates `item.enrichment` strictly when exactly 1 bibliography entry matches; flags
 * `item.bibliographyCollision = true` if 2+ entries collide on the same author-year signature.
 */
export function enrichCitationItemWithBibliography(
  item: ExtractedCitationItem,
  entries: MinedBibliographyEntry[],
): void {
  if (entries.length === 0) return;
  const targetFirst = normalizeSurnameForKey(item.firstAuthorSurname);

  const byAuthorYear = entries.filter((entry) => {
    if (entry.year !== item.year) return false;
    if (item.yearSuffix && entry.yearSuffix && item.yearSuffix !== entry.yearSuffix) {
      return false;
    }
    if (item.yearSuffix && !entry.yearSuffix) {
      return false;
    }
    if (entry.normalizedFirstSurname === targetFirst) return true;
    // Institutional acronym match (e.g., "WHO" -> "World Health Organization")
    if (/^[A-Z]{2,6}$/.test(item.firstAuthorSurname.trim())) {
      const initials = entry.firstAuthorSurname
        .split(/\s+/)
        .filter((w) => w.length > 0 && /^[A-Z]/.test(w))
        .map((w) => w[0]!)
        .join('');
      if (initials === item.firstAuthorSurname.trim()) return true;
    }
    return false;
  });

  if (byAuthorYear.length === 0) return;

  let filtered: MinedBibliographyEntry[] = [];
  if (!item.hasEtAl && item.coAuthorSurnames.length === 0) {
    filtered = byAuthorYear.filter(
      (e) => e.authors.length === 1 && !e.hasEtAlOrEllipsis,
    );
  } else if (!item.hasEtAl && item.coAuthorSurnames.length >= 1) {
    const secondTarget = normalizeSurnameForKey(item.coAuthorSurnames[0]!);
    filtered = byAuthorYear.filter((e) => {
      const entrySecond = e.authors[1] ? normalizeSurnameForKey(e.authors[1].surname) : '';
      return entrySecond === secondTarget;
    });
  } else {
    // item.hasEtAl === true
    filtered = byAuthorYear.filter((e) => e.authors.length >= 3 || e.hasEtAlOrEllipsis);
    if (filtered.length === 0) {
      filtered = byAuthorYear.filter((e) => e.authors.length >= 2);
    }
  }

  if (filtered.length === 1) {
    const match = filtered[0]!;
    item.enrichment = {
      bibliographyEntryIndex: match.entryIndex,
      title: match.title,
      journal: match.journal,
      doi: match.doi,
    };
  } else if (filtered.length > 1) {
    item.bibliographyCollision = true;
  }
}
