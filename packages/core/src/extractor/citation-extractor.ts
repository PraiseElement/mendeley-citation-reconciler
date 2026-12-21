import { overlapsProtectedRange, type IndexedParagraph, type LoadedDocxManuscript } from '../docx/index.js';
import { isInstitutionalAuthorName } from '../schema/index.js';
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
  '(?:(?:[Vv]an\\s+der|[Vv]an\\s+den|[Vv]an\\s+de|[Vv]on\\s+der|[Vv]on\\s+dem|[Dd]e\\s+la|[Dd]e\\s+las|[Dd]e\\s+los|[Vv]an|[Vv]on|[Vv]ander|[Dd]e|[Dd]el|[Dd]ella|[Dd]i|[Dd]u|[Dd]a|[Dd]os|[Dd]as|[Ll]a|[Ll]e|[Ss]t\\.?)\\s+|[Aa]l-|[Dd][\'’])?';

const SURNAME_ATOM = `${PARTICLE_PATTERN}\\p{Lu}[\\p{L}'’\\-]*(?:-[\\p{L}]+)*`;

const AUTHOR_GROUP_SOURCE = `(?:${SURNAME_ATOM})(?:,?\\s+[Ee]t\\s+[Aa]l\\.?|(?:,\\s+${SURNAME_ATOM})*(?:,?\\s+(?:&|[Aa]nd)\\s+${SURNAME_ATOM})(?:,?\\s+[Ee]t\\s+[Aa]l\\.?)?)?`;

const YEAR_LIST_SOURCE =
  '(1[89]\\d{2}|20\\d{2}|2100)([a-z])?(?:\\s*(?:,\\s*(?:(?:1[89]\\d{2}|20\\d{2}|2100)[a-z]?|[a-z](?![\\p{L}]))|[–\\-]\\s*[a-z](?![\\p{L}])))*';

const LOCATOR_TAIL_SOURCE =
  '(?:\\s*[,:]\\s*(?:[Pp][Pp]?\\.?|[Pp]ages?|[Cc]haps?\\.?|[Cc]hapters?|[Ff]igs?\\.?|[Ff]igures?|[Ss]ecs?\\.?|[Ss]ections?)?\\s*\\d+(?:\\s*[–\\-]\\s*\\d+)?)';

const PAREN_SEGMENT_REGEX = new RegExp(
  `^(${AUTHOR_GROUP_SOURCE})\\s*(?:,\\s*|\\s+)(${YEAR_LIST_SOURCE})(${LOCATOR_TAIL_SOURCE})?$`,
  'u',
);

const ORG_OR_TITLE_PAREN_REGEX = new RegExp(
  `^([“"‘']?[\\p{Lu}][\\p{L}\\p{N}.'’\\-&/]*(?:\\s+[\\p{L}\\p{N}.'’\\-&/]+){0,8}[”"’']?)\\s*,\\s*(${YEAR_LIST_SOURCE})(${LOCATOR_TAIL_SOURCE})?$`,
  'u',
);

const NARRATIVE_REGEX = new RegExp(
  `(?<![\\p{L}\\d])(${AUTHOR_GROUP_SOURCE})(['’]s)?\\s*\\((${YEAR_LIST_SOURCE})(${LOCATOR_TAIL_SOURCE})?\\)`,
  'gu',
);

const INSTITUTIONAL_NARRATIVE_REGEX = new RegExp(
  `(?<![\\p{L}\\d])([\\p{Lu}][\\p{L}\\p{N}.'’\\-&]*(?:\\s+(?:of|for|and|&|in|on|to|the|[\\p{Lu}][\\p{L}\\p{N}.'’\\-&]*)){1,7})(['’]s)?\\s*\\((${YEAR_LIST_SOURCE})(${LOCATOR_TAIL_SOURCE})?\\)`,
  'gu',
);

const EMBEDDED_PERSONAL_IN_PAREN_REGEX = new RegExp(
  `(?<![\\p{L}\\d])(${AUTHOR_GROUP_SOURCE})\\s*,\\s*(${YEAR_LIST_SOURCE})(${LOCATOR_TAIL_SOURCE})?(?=$|[\\s,;:\\)])`,
  'gu',
);

const EMBEDDED_ORG_IN_PAREN_REGEX = new RegExp(
  `(?<![\\p{L}\\d])([\\p{Lu}][\\p{L}\\p{N}.'’\\-&]*(?:\\s+(?:of|for|and|&|in|on|to|the|[\\p{Lu}][\\p{L}\\p{N}.'’\\-&]*)){1,7})\\s*,\\s*(${YEAR_LIST_SOURCE})(${LOCATOR_TAIL_SOURCE})?(?=$|[\\s,;:\\)])`,
  'gu',
);

const ORG_CONNECTOR_WORDS = new Set([
  'of',
  'for',
  'and',
  '&',
  'in',
  'on',
  'to',
  'the',
  'at',
  'by',
  'with',
  'from',
  'into',
  'de',
  'la',
  'du',
  'des',
  'del',
  'van',
  'von',
  'und',
  'für',
]);

const NARRATIVE_LEADING_PROSE_WORDS = new Set([
  ...NON_AUTHOR_STOPWORDS,
  'a',
  'an',
  'as',
  'if',
  'or',
  'nor',
  'but',
  'yet',
  'so',
  'for',
  'with',
  'within',
  'without',
  'under',
  'over',
  'across',
  'through',
  'throughout',
  'beyond',
  'despite',
  'unlike',
  'whereas',
  'while',
  'although',
  'though',
  'because',
  'when',
  'where',
  'however',
  'moreover',
  'furthermore',
  'therefore',
  'thus',
  'hence',
  'meanwhile',
  'similarly',
  'conversely',
  'notably',
  'specifically',
  'importantly',
  'crucially',
  'indeed',
  'instead',
  'overall',
  'finally',
  'first',
  'second',
  'third',
  'traditionally',
  'historically',
  'recently',
  'previously',
  'currently',
  'following',
  'applying',
  'using',
  'building',
  'drawing',
  'based',
  'according',
  'compared',
  'coupled',
  'paired',
  'aligned',
  'guided',
  'informed',
  'supported',
  'driven',
  'enabled',
  'powered',
  'see',
  'cf',
  'per',
  'via',
  'both',
  'each',
  'every',
  'all',
  'some',
  'many',
  'most',
  'several',
  'various',
  'other',
  'such',
]);

function validateOrgOrTitleClause(rawClause: string): string | null {
  const stripped = rawClause
    .trim()
    .replace(/^[“"‘']+|[”"’']+$/g, '')
    .replace(/[,;\s]+$/, '')
    .trim();
  if (!stripped || /[=<>]/.test(stripped)) return null;

  const words = stripped.split(/\s+/);
  if (words.length < 1 || words.length > 9) return null;

  const firstClean = words[0]!.toLowerCase().replace(/\.$/, '');
  if (
    NON_AUTHOR_STOPWORDS.has(firstClean) ||
    /^q[1-4]$/i.test(firstClean) ||
    /^(?:stage|step|tier|level|part|item|box|goal|aim|task|wave|round|cycle|year|fiscal|fy|annex|schedule|clause|article|rule)$/i.test(
      firstClean,
    )
  ) {
    return null;
  }

  // Must start with an uppercase letter and contain at least one word with >= 2 letters
  if (!/^\p{Lu}/u.test(words[0]!) || !words.some((w) => /[\p{L}]{2,}/u.test(w))) {
    return null;
  }

  const firstAlphaLen = (words[0]!.match(/\p{L}/gu) ?? []).length;

  for (let i = 0; i < words.length; i += 1) {
    const w = words[i]!;
    const lower = w.toLowerCase().replace(/[.,:;]+$/, '');
    if (i > 0 && ORG_CONNECTOR_WORDS.has(lower)) continue;
    if (/^\p{Lu}/u.test(w)) continue;
    // Allow version/numeric token after a substantial capitalized title word (e.g. "Logistics 4.0")
    if (i > 0 && firstAlphaLen >= 4 && /^\d+(?:\.\d+)?$/.test(w)) continue;
    return null;
  }

  return stripped;
}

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
  const parts = rawYears
    .split(/\s*,\s*/)
    .map((p) => p.trim())
    .filter((p) => p.length > 0);

  let lastYear: number | null = null;
  for (const part of parts) {
    // Handle suffix ranges like "2026a-c" or "2026a–c"
    const rangeMatch = part.match(/^(1[89]\d{2}|20\d{2}|2100)([a-z])\s*[–\-]\s*([a-z])$/i);
    if (rangeMatch?.[1] && rangeMatch[2] && rangeMatch[3]) {
      const year = Number.parseInt(rangeMatch[1], 10);
      const startCode = rangeMatch[2].toLowerCase().charCodeAt(0);
      const endCode = rangeMatch[3].toLowerCase().charCodeAt(0);
      lastYear = year;
      if (endCode >= startCode && endCode - startCode <= 10) {
        for (let c = startCode; c <= endCode; c += 1) {
          result.push({ year, yearSuffix: String.fromCharCode(c) });
        }
      } else {
        result.push({ year, yearSuffix: rangeMatch[2].toLowerCase() });
        result.push({ year, yearSuffix: rangeMatch[3].toLowerCase() });
      }
      continue;
    }

    // Handle full year with optional suffix ("2026", "2026a", "2026b")
    const fullMatch = part.match(/^(1[89]\d{2}|20\d{2}|2100)([a-z])?$/i);
    if (fullMatch?.[1]) {
      const year = Number.parseInt(fullMatch[1], 10);
      lastYear = year;
      result.push({
        year,
        yearSuffix: (fullMatch[2] ?? '').toLowerCase(),
      });
      continue;
    }

    // Handle shorthand suffix continuing the previous year ("2026a, b, c")
    const suffixOnly = part.match(/^([a-z])$/i);
    if (suffixOnly?.[1] && lastYear !== null) {
      result.push({
        year: lastYear,
        yearSuffix: suffixOnly[1].toLowerCase(),
      });
    }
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
  if (m) {
    const rawAuthors = m[1] ?? '';
    const rawYears = m[2] ?? '';
    const rawLocator = m[5];

    const parsedAuthors = parseAuthorClause(rawAuthors);
    if (parsedAuthors) {
      const years = parseYearsList(rawYears);
      if (years.length > 0) {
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
    }
  }

  // Fallback for multi-word institutional / organizational / title-cited parenthetical segments
  // such as "(European Commission, 2011)", "(Community Pharmacy England, 2026)", or "(Logistics 4.0, 2022)"
  const orgMatch = remaining.match(ORG_OR_TITLE_PAREN_REGEX);
  if (!orgMatch) return null;

  const validOrgOrTitle = validateOrgOrTitleClause(orgMatch[1] ?? '');
  if (!validOrgOrTitle) return null;

  const orgYears = parseYearsList(orgMatch[2] ?? '');
  if (orgYears.length === 0) return null;

  const { locatorLabel, locator } = parseLocator(orgMatch[5]);

  return orgYears.map(({ year, yearSuffix }, idx) => ({
    rawItemText: remaining,
    firstAuthorSurname: validOrgOrTitle,
    coAuthorSurnames: [],
    hasEtAl: false,
    year,
    yearSuffix,
    prefix: idx === 0 ? prefix : undefined,
    locatorLabel: idx === orgYears.length - 1 ? locatorLabel : undefined,
    locator: idx === orgYears.length - 1 ? locator : undefined,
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

    if (allValid && items.length > 0) {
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
      continue;
    }

    // 1b. Mixed prose + citation(s) inside parentheses:
    // e.g. "(Ki = 0.75 nM for the wild-type; Rawat et al., 2003)",
    //      "(cf. alkyl-substituted diaryl ethers; Freundlich et al., 2009)",
    //      "(as reported by Rawat et al., 2003)",
    //      "(Rawat et al., 2003, and references therein)",
    //      "(Smith, 1998, as cited in Jones, 2020)"
    const innerBaseOffset = span.start + 1;
    interface ParenSlice {
      absStart: number;
      absEnd: number;
      text: string;
      parsed: ExtractedCitationItem[] | null;
    }
    const slices: ParenSlice[] = [];
    let cursor = 0;
    for (let sIdx = 0; sIdx < segments.length; sIdx += 1) {
      const rawSeg = segments[sIdx]!;
      const leadingWs = rawSeg.length - rawSeg.trimStart().length;
      const trimmed = rawSeg.trim();
      const absStart = innerBaseOffset + cursor + leadingWs;
      const absEnd = absStart + trimmed.length;
      slices.push({
        absStart,
        absEnd,
        text: trimmed,
        parsed: trimmed ? parseParentheticalSegment(trimmed) : null,
      });
      cursor += rawSeg.length + 1; // +1 for ';'
    }

    // Pass A: Group contiguous pure-citation semicolon slices (preserving surrounding prose & formatting!)
    let idx = 0;
    while (idx < slices.length) {
      const current = slices[idx]!;
      if (!current.parsed) {
        idx += 1;
        continue;
      }
      const groupStart = current.absStart;
      let groupEnd = current.absEnd;
      const groupItems: ExtractedCitationItem[] = [...current.parsed];
      let j = idx + 1;
      while (j < slices.length && slices[j]!.parsed) {
        groupEnd = slices[j]!.absEnd;
        groupItems.push(...slices[j]!.parsed!);
        j += 1;
      }

      if (
        !overlapsProtectedRange(para, groupStart, groupEnd) &&
        !overlapsAny(claimedSpans, groupStart, groupEnd)
      ) {
        claimedSpans.push({ start: groupStart, end: groupEnd });
        for (const item of groupItems) {
          enrichCitationItemWithBibliography(item, minedBibliography);
        }
        occurrences.push({
          occurrenceId: '',
          paragraphIndex: para.paragraphIndex,
          xmlPart: para.xmlPart,
          containerKind: para.containerKind,
          startOffset: groupStart,
          endOffset: groupEnd,
          rawText: text.slice(groupStart, groupEnd),
          contextSnippet: buildContextSnippet(text, groupStart, groupEnd),
          mode: 'embedded-parenthetical',
          items: groupItems,
          dedupGroupKey: buildDedupGroupKey(groupItems),
        });
      }
      idx = j;
    }

    // Pass B: Extract embedded "Author, YYYY" or "Org Name, YYYY" citations inside mixed prose slices
    for (const slice of slices) {
      if (slice.parsed || !slice.text) continue;
      if (!/(?:1[89]\d{2}|20\d{2}|2100)/.test(slice.text)) continue;

      // B1. Multi-word institutional embedded citations inside mixed paren prose
      EMBEDDED_ORG_IN_PAREN_REGEX.lastIndex = 0;
      for (const om of slice.text.matchAll(EMBEDDED_ORG_IN_PAREN_REGEX)) {
        const rawPhrase = om[1] ?? '';
        const rawYears = om[2] ?? '';
        const rawLocator = om[5];
        const relStart = om.index ?? -1;
        if (relStart < 0) continue;
        const relEnd = relStart + om[0].length;

        const tokenMatches = Array.from(rawPhrase.matchAll(/\S+/g));
        let firstValidIdx = 0;
        while (firstValidIdx < tokenMatches.length) {
          const tok = tokenMatches[firstValidIdx]![0]
            .toLowerCase()
            .replace(/^[“"‘']+|[”"’'.,:;]+$/g, '');
          if (NARRATIVE_LEADING_PROSE_WORDS.has(tok) || ORG_CONNECTOR_WORDS.has(tok)) {
            firstValidIdx += 1;
          } else {
            break;
          }
        }
        if (tokenMatches.length - firstValidIdx < 2) continue;
        const trimOffset = tokenMatches[firstValidIdx]!.index ?? 0;
        const candidateOrg = rawPhrase.slice(trimOffset).trim();
        if (!candidateOrg || !isInstitutionalAuthorName(candidateOrg)) continue;

        const years = parseYearsList(rawYears);
        if (years.length === 0) continue;

        const absStart = slice.absStart + relStart + trimOffset;
        const absEnd = slice.absStart + relEnd;
        if (overlapsProtectedRange(para, absStart, absEnd)) continue;
        if (overlapsAny(claimedSpans, absStart, absEnd)) continue;

        const { locatorLabel, locator } = parseLocator(rawLocator);
        const spanText = text.slice(absStart, absEnd);
        const embeddedItems: ExtractedCitationItem[] = years.map(({ year, yearSuffix }, yIdx) => ({
          rawItemText: spanText,
          firstAuthorSurname: candidateOrg,
          coAuthorSurnames: [],
          hasEtAl: false,
          year,
          yearSuffix,
          locatorLabel: yIdx === years.length - 1 ? locatorLabel : undefined,
          locator: yIdx === years.length - 1 ? locator : undefined,
        }));
        for (const item of embeddedItems) {
          enrichCitationItemWithBibliography(item, minedBibliography);
        }
        claimedSpans.push({ start: absStart, end: absEnd });
        occurrences.push({
          occurrenceId: '',
          paragraphIndex: para.paragraphIndex,
          xmlPart: para.xmlPart,
          containerKind: para.containerKind,
          startOffset: absStart,
          endOffset: absEnd,
          rawText: spanText,
          contextSnippet: buildContextSnippet(text, absStart, absEnd),
          mode: 'embedded-parenthetical',
          items: embeddedItems,
          dedupGroupKey: buildDedupGroupKey(embeddedItems),
        });
      }

      // B2. Personal author embedded citations inside mixed paren prose
      EMBEDDED_PERSONAL_IN_PAREN_REGEX.lastIndex = 0;
      for (const pm of slice.text.matchAll(EMBEDDED_PERSONAL_IN_PAREN_REGEX)) {
        let rawAuthors = pm[1] ?? '';
        const rawYears = pm[2] ?? '';
        const rawLocator = pm[5];
        let relStart = pm.index ?? -1;
        if (relStart < 0) continue;
        const relEnd = relStart + pm[0].length;

        while (rawAuthors.includes(',')) {
          const leadCommaMatch = rawAuthors.match(/^([^,]+),\s+/);
          if (!leadCommaMatch?.[1]) break;
          const leadWord = leadCommaMatch[1].trim().toLowerCase().replace(/\.$/, '');
          if (!NARRATIVE_LEADING_PROSE_WORDS.has(leadWord)) break;
          rawAuthors = rawAuthors.slice(leadCommaMatch[0].length);
          relStart += leadCommaMatch[0].length;
        }

        const parsedAuthors = parseAuthorClause(rawAuthors);
        if (!parsedAuthors) continue;
        const years = parseYearsList(rawYears);
        if (years.length === 0) continue;

        const absStart = slice.absStart + relStart;
        const absEnd = slice.absStart + relEnd;
        if (overlapsProtectedRange(para, absStart, absEnd)) continue;
        if (overlapsAny(claimedSpans, absStart, absEnd)) continue;

        const { locatorLabel, locator } = parseLocator(rawLocator);
        const spanText = text.slice(absStart, absEnd);
        const embeddedItems: ExtractedCitationItem[] = years.map(({ year, yearSuffix }, yIdx) => ({
          rawItemText: spanText,
          firstAuthorSurname: parsedAuthors.firstAuthorSurname,
          coAuthorSurnames: parsedAuthors.coAuthorSurnames,
          hasEtAl: parsedAuthors.hasEtAl,
          year,
          yearSuffix,
          locatorLabel: yIdx === years.length - 1 ? locatorLabel : undefined,
          locator: yIdx === years.length - 1 ? locator : undefined,
        }));
        for (const item of embeddedItems) {
          enrichCitationItemWithBibliography(item, minedBibliography);
        }
        claimedSpans.push({ start: absStart, end: absEnd });
        occurrences.push({
          occurrenceId: '',
          paragraphIndex: para.paragraphIndex,
          xmlPart: para.xmlPart,
          containerKind: para.containerKind,
          startOffset: absStart,
          endOffset: absEnd,
          rawText: spanText,
          contextSnippet: buildContextSnippet(text, absStart, absEnd),
          mode: 'embedded-parenthetical',
          items: embeddedItems,
          dedupGroupKey: buildDedupGroupKey(embeddedItems),
        });
      }
    }
  }

  // 2a. Multi-word institutional / corporate narrative citations (e.g. "European Commission (2013)",
  // "Community Pharmacy England (2026)", "NHS England (2023)", "World Health Organization (2022)")
  const knownBibMultiWordOrgs = new Set(
    minedBibliography
      .map((e) => normalizeSurnameForKey(e.firstAuthorSurname))
      .filter((s) => s.includes(' ')),
  );

  INSTITUTIONAL_NARRATIVE_REGEX.lastIndex = 0;
  for (const m of text.matchAll(INSTITUTIONAL_NARRATIVE_REGEX)) {
    const fullMatch = m[0];
    const matchStart = m.index ?? -1;
    if (matchStart < 0) continue;
    const matchEnd = matchStart + fullMatch.length;

    const rawPhrase = m[1] ?? '';
    const possessive = m[2];
    const rawYears = m[3] ?? '';
    const rawLocator = m[6];

    // Strip any leading sentence/clause starter words (e.g. "Applying", "Under", "Following", "The")
    const tokenMatches = Array.from(rawPhrase.matchAll(/\S+/g));
    let firstValidTokenIdx = 0;
    while (firstValidTokenIdx < tokenMatches.length) {
      const tok = tokenMatches[firstValidTokenIdx]![0]
        .toLowerCase()
        .replace(/^[“"‘']+|[”"’'.,:;]+$/g, '');
      if (NARRATIVE_LEADING_PROSE_WORDS.has(tok) || ORG_CONNECTOR_WORDS.has(tok)) {
        firstValidTokenIdx += 1;
      } else {
        break;
      }
    }

    if (tokenMatches.length - firstValidTokenIdx < 2) continue;
    const trimOffsetInPhrase = tokenMatches[firstValidTokenIdx]!.index ?? 0;
    const candidateOrg = rawPhrase.slice(trimOffsetInPhrase).trim();
    if (!candidateOrg) continue;

    const isKnownOrg =
      isInstitutionalAuthorName(candidateOrg) ||
      knownBibMultiWordOrgs.has(normalizeSurnameForKey(candidateOrg));
    if (!isKnownOrg) continue;

    const years = parseYearsList(rawYears);
    if (years.length === 0) continue;

    const effectiveMatchStart = matchStart + trimOffsetInPhrase;
    let targetStart = effectiveMatchStart;
    const targetEnd = matchEnd;
    let mode: 'narrative' | 'suppress-author' = 'narrative';
    if (possessive) {
      const parenRel = text.slice(effectiveMatchStart, matchEnd).indexOf('(');
      if (parenRel !== -1) {
        targetStart = effectiveMatchStart + parenRel;
        mode = 'suppress-author';
      }
    }

    if (overlapsProtectedRange(para, effectiveMatchStart, targetEnd)) continue;
    if (overlapsAny(claimedSpans, targetStart, targetEnd)) continue;

    const { locatorLabel, locator } = parseLocator(rawLocator);
    const spanText = text.slice(targetStart, targetEnd);
    const items: ExtractedCitationItem[] = years.map(({ year, yearSuffix }, idx) => ({
      rawItemText: spanText,
      firstAuthorSurname: candidateOrg,
      coAuthorSurnames: [],
      hasEtAl: false,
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
      rawText: spanText,
      contextSnippet: buildContextSnippet(text, targetStart, targetEnd),
      mode,
      items,
      dedupGroupKey: buildDedupGroupKey(items),
    });
  }

  // 2b. Personal narrative citations: "Jumper et al. (2021)", "Trott and Olson's (2010)"
  NARRATIVE_REGEX.lastIndex = 0;
  for (const m of text.matchAll(NARRATIVE_REGEX)) {
    const fullMatch = m[0];
    let matchStart = m.index ?? -1;
    if (matchStart < 0) continue;
    const matchEnd = matchStart + fullMatch.length;

    let rawAuthors = m[1] ?? '';
    const possessive = m[2];
    const rawYears = m[3] ?? '';
    const rawLocator = m[6];

    // Strip any capitalized sentence-initial discourse adverb before a comma
    // (e.g. "However, Smith and Jones (2020)" -> "Smith and Jones (2020)")
    while (rawAuthors.includes(',')) {
      const leadCommaMatch = rawAuthors.match(/^([^,]+),\s+/);
      if (!leadCommaMatch?.[1]) break;
      const leadWord = leadCommaMatch[1].trim().toLowerCase().replace(/\.$/, '');
      if (!NARRATIVE_LEADING_PROSE_WORDS.has(leadWord)) break;
      rawAuthors = rawAuthors.slice(leadCommaMatch[0].length);
      matchStart += leadCommaMatch[0].length;
    }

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
