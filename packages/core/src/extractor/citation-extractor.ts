import { overlapsProtectedRange, type IndexedParagraph, type LoadedDocxManuscript } from '../docx/index.js';
import {
  enrichCitationItemWithBibliography,
  mineManuscriptBibliography,
  normalizeSurnameForKey,
} from './bibliography-miner.js';
import type {
  ExtractedCitationItem,
  ExtractedCitationOccurrence,
  ManuscriptExtractionResult,
} from './types.js';

const LEAD_PREFIX_REGEX =
  /^(?:for\s+a\s+review,?\s+see|see\s+also|reviewed\s+in|cited\s+in|adapted\s+from|see|e\.g\.,?|i\.e\.,?|cf\.?|compare|also)\s+/i;

const NON_AUTHOR_STOPWORDS = new Set([
  'in',
  'on',
  'at',
  'by',
  'from',
  'since',
  'during',
  'until',
  'after',
  'before',
  'between',
  'around',
  'circa',
  'the',
  'this',
  'that',
  'these',
  'those',
  'table',
  'tables',
  'figure',
  'figures',
  'fig',
  'figs',
  'section',
  'sections',
  'sec',
  'chapter',
  'chapters',
  'chap',
  'equation',
  'equations',
  'eq',
  'appendix',
  'supplement',
  'supplementary',
  'version',
  'release',
  'edition',
  'copyright',
  'january',
  'february',
  'march',
  'april',
  'may',
  'june',
  'july',
  'august',
  'september',
  'october',
  'november',
  'december',
  'spring',
  'summer',
  'autumn',
  'fall',
  'winter',
  'study',
  'trial',
  'cohort',
  'survey',
  'report',
  'act',
  'law',
  'code',
  'iso',
  'ieee',
  'astm',
  'model',
  'dataset',
  'protocol',
  'algorithm',
  'reference',
  'references',
  'note',
  'notes',
  'group',
  'case',
  'series',
  'phase',
  'cohort',
  'data',
  'panel',
]);

const PARTICLE_PATTERN =
  '(?:(?:van\\s+der|van\\s+den|van\\s+de|von\\s+der|von\\s+dem|de\\s+la|de\\s+las|de\\s+los|van|von|Vander|de|del|della|di|du|da|dos|das|la|le|St\\.?)\\s+)?';

const SURNAME_ATOM = `${PARTICLE_PATTERN}[\\p{L}][\\p{L}'’\\-]*(?:-[\\p{L}]+)*`;

const AUTHOR_GROUP_SOURCE = `(?:${SURNAME_ATOM})(?:\\s+et\\s+al\\.?|(?:,\\s+${SURNAME_ATOM})*(?:,?\\s+(?:&|and)\\s+${SURNAME_ATOM})(?:,?\\s+et\\s+al\\.?)?)?`;

const YEAR_LIST_SOURCE =
  '(1[89]\\d{2}|20\\d{2}|2100)([a-f])?(?:\\s*,\\s*(?:1[89]\\d{2}|20\\d{2}|2100)[a-f]?)*';

const PAREN_SEGMENT_REGEX = new RegExp(
  `^(${AUTHOR_GROUP_SOURCE})\\s*(?:,\\s*|\\s+)(${YEAR_LIST_SOURCE})((?:\\s*[,:]\\s*(?:pp?\\.?|pages?|chaps?\\.?|chapters?|figs?\\.?|figures?|secs?\\.?|sections?)?\\s*\\d+(?:\\s*[–\\-]\\s*\\d+)?))?$`,
  'iu',
);

const NARRATIVE_REGEX = new RegExp(
  `(?<![\\p{L}\\d])(${AUTHOR_GROUP_SOURCE})(['’]s)?\\s*\\((${YEAR_LIST_SOURCE})((?:\\s*[,:]\\s*(?:pp?\\.?|pages?|chaps?\\.?|chapters?|figs?\\.?|figures?|secs?\\.?|sections?)?\\s*\\d+(?:\\s*[–\\-]\\s*\\d+)?))?\\)`,
  'giu',
);

function parseLocator(rawLocator?: string): { locatorLabel?: string; locator?: string } {
  if (!rawLocator) return {};
  const cleaned = rawLocator.trim().replace(/^[,:]\s*/, '').trim();
  if (!cleaned) return {};

  const pageMatch = cleaned.match(/^(?:pp?\.?|pages?)\s*(\d+(?:\s*[–\-]\s*\d+)?)$/i);
  if (pageMatch?.[1]) {
    return {
      locatorLabel: 'page',
      locator: pageMatch[1].replace(/\s*[–\-]\s*/g, '-'),
    };
  }

  const colonPageMatch = cleaned.match(/^(\d+(?:\s*[–\-]\s*\d+)?)$/);
  if (colonPageMatch?.[1] && rawLocator.trim().startsWith(':')) {
    return {
      locatorLabel: 'page',
      locator: colonPageMatch[1].replace(/\s*[–\-]\s*/g, '-'),
    };
  }

  const chapMatch = cleaned.match(/^(?:chaps?\.?|chapters?)\s*(\d+(?:\s*[–\-]\s*\d+)?)$/i);
  if (chapMatch?.[1]) {
    return {
      locatorLabel: 'chapter',
      locator: chapMatch[1].replace(/\s*[–\-]\s*/g, '-'),
    };
  }

  const figMatch = cleaned.match(/^(?:figs?\.?|figures?)\s*(\d+(?:\s*[–\-]\s*\d+)?)$/i);
  if (figMatch?.[1]) {
    return {
      locatorLabel: 'figure',
      locator: figMatch[1].replace(/\s*[–\-]\s*/g, '-'),
    };
  }

  const secMatch = cleaned.match(/^(?:secs?\.?|sections?)\s*(\d+(?:\s*[–\-]\s*\d+)?)$/i);
  if (secMatch?.[1]) {
    return {
      locatorLabel: 'section',
      locator: secMatch[1].replace(/\s*[–\-]\s*/g, '-'),
    };
  }

  return {};
}

function parseAuthorClause(rawAuthors: string): {
  firstAuthorSurname: string;
  coAuthorSurnames: string[];
  hasEtAl: boolean;
} | null {
  const cleaned = rawAuthors.trim().replace(/[,;\s]+$/, '');
  if (!cleaned) return null;

  const hasEtAl = /\bet\s+al\.?$/i.test(cleaned);
  const withoutEtAl = cleaned.replace(/,?\s*\bet\s+al\.?$/i, '').trim();
  if (!withoutEtAl) return null;

  // Split multi-author names on ", &", ", and", "&", "and", or ","
  const tokens = withoutEtAl
    .split(/\s*(?:,\s*(?:&|and)\s+|\s+(?:&|and)\s+|,\s*)/i)
    .map((t) => t.trim())
    .filter((t) => t.length > 0);

  if (tokens.length === 0) return null;

  const first = tokens[0]!;
  // Reject obvious stopword or non-author phrase
  const firstWords = first.split(/\s+/);
  const checkWord = firstWords[0]!.toLowerCase().replace(/\.$/, '');
  if (firstWords.length === 1 && NON_AUTHOR_STOPWORDS.has(checkWord)) {
    return null;
  }
  if (
    firstWords.length >= 2 &&
    NON_AUTHOR_STOPWORDS.has(checkWord) &&
    !['van', 'von', 'vander', 'de', 'del', 'della', 'di', 'du', 'da', 'la', 'le', 'st'].includes(
      checkWord,
    )
  ) {
    return null;
  }
  // Require at least one letter and starting letter uppercase or valid particle
  if (!/[\p{L}]/u.test(first)) return null;
  const startsValid =
    /^\p{Lu}/u.test(first) ||
    /^(?:van|von|de|del|della|di|du|da|dos|das|la|le|st\.?)\s+/i.test(first);
  if (!startsValid) return null;

  // Reject trailing digits or obvious prose tokens
  if (/\d/.test(first)) return null;

  return {
    firstAuthorSurname: first,
    coAuthorSurnames: tokens.slice(1),
    hasEtAl,
  };
}

function parseYearsList(rawYears: string): Array<{ year: number; yearSuffix: string }> {
  const result: Array<{ year: number; yearSuffix: string }> = [];
  for (const m of rawYears.matchAll(/(1[89]\d{2}|20\d{2}|2100)([a-f])?/gi)) {
    result.push({
      year: Number.parseInt(m[1]!, 10),
      yearSuffix: (m[2] ?? '').toLowerCase(),
    });
  }
  return result;
}

function parseParentheticalSegment(segment: string): ExtractedCitationItem[] | null {
  let remaining = segment.trim();
  if (!remaining) return null;

  let prefix: string | undefined;
  const prefixMatch = remaining.match(LEAD_PREFIX_REGEX);
  if (prefixMatch) {
    prefix = prefixMatch[0].trim();
    remaining = remaining.slice(prefixMatch[0].length).trim();
  }

  const m = remaining.match(PAREN_SEGMENT_REGEX);
  if (!m) return null;

  const rawAuthors = m[1] ?? '';
  const rawYears = m[2] ?? '';
  const rawLocator = m[5];

  const parsedAuthors = parseAuthorClause(rawAuthors);
  if (!parsedAuthors) return null;

  const years = parseYearsList(rawYears);
  if (years.length === 0) return null;

  const { locatorLabel, locator } = parseLocator(rawLocator);

  return years.map(({ year, yearSuffix }, idx) => ({
    rawItemText: remaining,
    firstAuthorSurname: parsedAuthors.firstAuthorSurname,
    coAuthorSurnames: parsedAuthors.coAuthorSurnames,
    hasEtAl: parsedAuthors.hasEtAl,
    year,
    yearSuffix,
    prefix: idx === 0 ? prefix : undefined,
    locatorLabel: idx === years.length - 1 ? locatorLabel : undefined,
    locator: idx === years.length - 1 ? locator : undefined,
  }));
}

function buildContextSnippet(text: string, start: number, end: number): string {
  const ctxStart = Math.max(0, start - 35);
  const ctxEnd = Math.min(text.length, end + 35);
  const prefix = ctxStart > 0 ? '…' : '';
  const suffix = ctxEnd < text.length ? '…' : '';
  return `${prefix}${text.slice(ctxStart, ctxEnd).trim()}${suffix}`;
}

function buildDedupGroupKey(items: ExtractedCitationItem[]): string {
  return items
    .map((item) => {
      const surname = normalizeSurnameForKey(item.firstAuthorSurname);
      const co = item.hasEtAl
        ? 'etal'
        : item.coAuthorSurnames.map(normalizeSurnameForKey).join(',');
      return `${surname}|${co}|${item.year}${item.yearSuffix}`;
    })
    .sort()
    .join(';');
}

function extractBalancedBrackets(
  text: string,
  openChar: '(' | '[',
  closeChar: ')' | ']',
): Array<{ start: number; end: number; inner: string }> {
  const spans: Array<{ start: number; end: number; inner: string }> = [];
  let i = 0;
  while (i < text.length) {
    if (text[i] === openChar) {
      let depth = 1;
      let j = i + 1;
      while (j < text.length && depth > 0) {
        if (text[j] === openChar) depth += 1;
        else if (text[j] === closeChar) depth -= 1;
        j += 1;
      }
      if (depth === 0) {
        spans.push({
          start: i,
          end: j,
          inner: text.slice(i + 1, j - 1),
        });
        i = j;
        continue;
      }
    }
    i += 1;
  }
  return spans;
}

function overlapsAny(
  ranges: Array<{ start: number; end: number }>,
  start: number,
  end: number,
): boolean {
  for (const r of ranges) {
    if (start < r.end && end > r.start) return true;
  }
  return false;
}

function extractFromParagraph(
  para: IndexedParagraph,
  minedBibliography: ReturnType<typeof mineManuscriptBibliography>['entries'],
): ExtractedCitationOccurrence[] {
  const text = para.fullText;
  if (!text.trim() || para.isInsideSmartBibliographySdt) return [];
  if (overlapsProtectedRange(para, 0, text.length) && para.protectedRanges.some((r) => r.reason === 'bibliography-section')) {
    return [];
  }

  const occurrences: ExtractedCitationOccurrence[] = [];
  const claimedSpans: Array<{ start: number; end: number }> = [];

  // 1. Parenthetical citations: (...) and author-date [...]
  const bracketCandidates = [
    ...extractBalancedBrackets(text, '(', ')'),
    ...extractBalancedBrackets(text, '[', ']'),
  ];

  for (const span of bracketCandidates) {
    if (overlapsProtectedRange(para, span.start, span.end)) continue;
    if (!/(?:1[89]\d{2}|20\d{2}|2100)/.test(span.inner)) continue;

    // Require every semicolon-separated segment to parse as a valid author-date clause
    const segments = span.inner.split(';');
    const items: ExtractedCitationItem[] = [];
    let allValid = true;
    for (const seg of segments) {
      const parsed = parseParentheticalSegment(seg);
      if (!parsed) {
        allValid = false;
        break;
      }
      items.push(...parsed);
    }

    if (!allValid || items.length === 0) continue;

    claimedSpans.push({ start: span.start, end: span.end });
    for (const item of items) {
      enrichCitationItemWithBibliography(item, minedBibliography);
    }
    occurrences.push({
      occurrenceId: '',
      paragraphIndex: para.paragraphIndex,
      xmlPart: para.xmlPart,
      containerKind: para.containerKind,
      startOffset: span.start,
      endOffset: span.end,
      rawText: text.slice(span.start, span.end),
      contextSnippet: buildContextSnippet(text, span.start, span.end),
      mode: 'parenthetical',
      items,
      dedupGroupKey: buildDedupGroupKey(items),
    });
  }

  // 2. Narrative citations: "Jumper et al. (2021)", "Trott and Olson's (2010)"
  NARRATIVE_REGEX.lastIndex = 0;
  for (const m of text.matchAll(NARRATIVE_REGEX)) {
    const fullMatch = m[0];
    const matchStart = m.index ?? -1;
    if (matchStart < 0) continue;
    const matchEnd = matchStart + fullMatch.length;

    const rawAuthors = m[1] ?? '';
    const possessive = m[2];
    const rawYears = m[3] ?? '';
    const rawLocator = m[6];

    const parsedAuthors = parseAuthorClause(rawAuthors);
    if (!parsedAuthors) continue;

    const years = parseYearsList(rawYears);
    if (years.length === 0) continue;

    // For possessive narratives ("Trott and Olson's (2010)"), target strictly the "(2010)" span
    let targetStart = matchStart;
    const targetEnd = matchEnd;
    let mode: 'narrative' | 'suppress-author' = 'narrative';
    if (possessive) {
      const parenRel = fullMatch.indexOf('(');
      if (parenRel !== -1) {
        targetStart = matchStart + parenRel;
        mode = 'suppress-author';
      }
    }

    if (overlapsProtectedRange(para, targetStart, targetEnd)) continue;
    if (overlapsAny(claimedSpans, targetStart, targetEnd)) continue;

    // Also skip if the author portion itself overlaps a protected smart citation
    if (overlapsProtectedRange(para, matchStart, targetEnd)) continue;

    const { locatorLabel, locator } = parseLocator(rawLocator);
    const items: ExtractedCitationItem[] = years.map(({ year, yearSuffix }, idx) => ({
      rawItemText: fullMatch,
      firstAuthorSurname: parsedAuthors.firstAuthorSurname,
      coAuthorSurnames: parsedAuthors.coAuthorSurnames,
      hasEtAl: parsedAuthors.hasEtAl,
      year,
      yearSuffix,
      locatorLabel: idx === years.length - 1 ? locatorLabel : undefined,
      locator: idx === years.length - 1 ? locator : undefined,
    }));

    for (const item of items) {
      enrichCitationItemWithBibliography(item, minedBibliography);
    }

    claimedSpans.push({ start: targetStart, end: targetEnd });
    occurrences.push({
      occurrenceId: '',
      paragraphIndex: para.paragraphIndex,
      xmlPart: para.xmlPart,
      containerKind: para.containerKind,
      startOffset: targetStart,
      endOffset: targetEnd,
      rawText: text.slice(targetStart, targetEnd),
      contextSnippet: buildContextSnippet(text, targetStart, targetEnd),
      mode,
      items,
      dedupGroupKey: buildDedupGroupKey(items),
    });
  }

  occurrences.sort((a, b) => a.startOffset - b.startOffset);
  return occurrences;
}

/**
 * Scan a loaded `.docx` manuscript, mine & protect its plain-text References section,
 * skip all existing smart citations/fields/equations, and return enriched author-date citations.
 */
export function extractCitationsFromDocx(
  manuscript: LoadedDocxManuscript,
): ManuscriptExtractionResult {
  const bibResult = mineManuscriptBibliography(manuscript.paragraphs);

  const allOccurrences: ExtractedCitationOccurrence[] = [];
  for (const para of manuscript.paragraphs) {
    allOccurrences.push(...extractFromParagraph(para, bibResult.entries));
  }

  allOccurrences.sort((a, b) =>
    a.paragraphIndex !== b.paragraphIndex
      ? a.paragraphIndex - b.paragraphIndex
      : a.startOffset - b.startOffset,
  );
  allOccurrences.forEach((occ, idx) => {
    occ.occurrenceId = `cit-${idx + 1}`;
  });

  return {
    sha256: manuscript.sha256,
    contentSha256: manuscript.contentSha256,
    totalParagraphs: manuscript.paragraphs.length,
    existingSmartCitationCount: manuscript.existingSmartCitationCount,
    hasExistingSmartBibliography: manuscript.hasExistingSmartBibliography,
    bibliographyHeadingParagraphIndex: bibResult.headingParagraphIndex,
    protectedBibliographyParagraphIndices: bibResult.protectedParagraphIndices,
    minedBibliography: bibResult.entries,
    occurrences: allOccurrences,
  };
}
