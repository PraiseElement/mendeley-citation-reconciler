import {
  extractValidUuid,
  normalizeDoi,
  normalizePmid,
  parseAuthorFullName,
  type CanonicalReference,
  type CslDate,
  type CslItemData,
  type CslItemType,
} from '../schema/index.js';

const RIS_LINE_REGEX = /^([A-Z0-9]{2})  - ?(.*)$/;

const RIS_TYPE_MAP: Record<string, CslItemType> = {
  JOUR: 'article-journal',
  ABST: 'article-journal',
  INPR: 'article-journal',
  JFULL: 'article-journal',
  EJOUR: 'article-journal',
  BOOK: 'book',
  EDBOOK: 'book',
  CHAP: 'chapter',
  SECT: 'chapter',
  CONF: 'paper-conference',
  CPAPER: 'paper-conference',
  THES: 'thesis',
  RPRT: 'report',
  ELEC: 'webpage',
  WEB: 'webpage',
  BLOG: 'webpage',
  PAT: 'patent',
  DATA: 'dataset',
  UNPB: 'manuscript',
  STAT: 'legislation',
  CASE: 'legal_case',
  BILL: 'bill',
  HEAR: 'bill',
  ENCYC: 'entry-encyclopedia',
  MGZN: 'article-magazine',
  NEWS: 'article-newspaper',
  MPCT: 'motion_picture',
  VIDEO: 'motion_picture',
  COMP: 'software',
  GEN: 'article',
};

function parseRisDate(values: string[]): CslDate | undefined {
  for (const raw of values) {
    const trimmed = raw.trim();
    if (!trimmed) continue;
    const slashMatch = trimmed.match(/^(\d{4})(?:\/(\d{1,2})?)?(?:\/(\d{1,2})?)?/);
    if (slashMatch?.[1]) {
      const parts = [Number.parseInt(slashMatch[1], 10)];
      if (slashMatch[2]) {
        const m = Number.parseInt(slashMatch[2], 10);
        if (m >= 1 && m <= 12) {
          parts.push(m);
          if (slashMatch[3]) {
            const d = Number.parseInt(slashMatch[3], 10);
            if (d >= 1 && d <= 31) {
              parts.push(d);
            }
          }
        }
      }
      return { 'date-parts': [parts] };
    }

    const dashMatch = trimmed.match(/^(\d{4})(?:-(\d{1,2}))?(?:-(\d{1,2}))?/);
    if (dashMatch?.[1]) {
      const parts = [Number.parseInt(dashMatch[1], 10)];
      if (dashMatch[2]) {
        const m = Number.parseInt(dashMatch[2], 10);
        if (m >= 1 && m <= 12) {
          parts.push(m);
          if (dashMatch[3]) {
            const d = Number.parseInt(dashMatch[3], 10);
            if (d >= 1 && d <= 31) {
              parts.push(d);
            }
          }
        }
      }
      return { 'date-parts': [parts] };
    }

    const yearMatch = trimmed.match(/\b(1\d{3}|20\d{2}|2100)\b/);
    if (yearMatch?.[1]) {
      return { 'date-parts': [[Number.parseInt(yearMatch[1], 10)]] };
    }
  }
  return undefined;
}

function firstTagValue(tags: Record<string, string[]>, keys: string[]): string | undefined {
  for (const key of keys) {
    const val = tags[key]?.[0]?.trim();
    if (val) return val;
  }
  return undefined;
}

function allTagValues(tags: Record<string, string[]>, keys: string[]): string[] {
  const result: string[] = [];
  for (const key of keys) {
    const arr = tags[key];
    if (arr) {
      for (const item of arr) {
        const trimmed = item.trim();
        if (trimmed) result.push(trimmed);
      }
    }
  }
  return result;
}

function buildRisRecord(
  tags: Record<string, string[]>,
  recordIndex: number,
): CanonicalReference | null {
  if (Object.keys(tags).length === 0) return null;

  const ty = firstTagValue(tags, ['TY'])?.toUpperCase();
  const type: CslItemType = (ty && RIS_TYPE_MAP[ty]) || 'article';

  const authors = allTagValues(tags, ['AU', 'A1']).map(parseAuthorFullName);
  const editors = allTagValues(tags, ['ED', 'A2']).map(parseAuthorFullName);
  const title = firstTagValue(tags, ['TI', 'T1']);
  const containerTitle = firstTagValue(tags, ['T2', 'JO', 'JF', 'BT']);
  const containerTitleShort = firstTagValue(tags, ['JA', 'J1', 'J2']);
  const issued = parseRisDate(allTagValues(tags, ['PY', 'Y1', 'DA']));

  const sp = firstTagValue(tags, ['SP']);
  const ep = firstTagValue(tags, ['EP']);
  let page: string | undefined;
  if (sp && ep && !sp.includes('-') && !sp.includes('–')) {
    page = `${sp}-${ep}`;
  } else if (sp) {
    page = sp.replace(/--+/g, '-');
  }

  let doiInfo: { canonical: string; lowercase: string } | null = null;
  for (const candidate of allTagValues(tags, ['DO', 'M3', 'L3', 'UR', 'N1'])) {
    doiInfo = normalizeDoi(candidate);
    if (doiInfo) break;
  }

  let pmid: string | null = null;
  for (const candidate of allTagValues(tags, ['PM', 'AN'])) {
    pmid = normalizePmid(candidate);
    if (pmid) break;
  }

  let issn: string | undefined;
  let isbn: string | undefined;
  for (const sn of allTagValues(tags, ['SN'])) {
    if (/^\d{4}-\d{3}[\dXx]$/.test(sn)) {
      issn = issn ?? sn;
    } else {
      isbn = isbn ?? sn;
    }
  }

  let mendeleyUuid: string | null = null;
  for (const candidate of allTagValues(tags, ['ID', 'U1', 'N1'])) {
    const valid = extractValidUuid(candidate);
    if (valid) {
      mendeleyUuid = valid;
      break;
    }
    const taggedUuid = candidate.match(
      /mendeley[-_]?uuid\s*[:=]\s*([0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12})/i,
    );
    if (taggedUuid?.[1]) {
      mendeleyUuid = taggedUuid[1].toLowerCase();
      break;
    }
  }

  const rawId = firstTagValue(tags, ['ID', 'AN']);
  const sourceRecordKey = mendeleyUuid ?? rawId ?? `ris:${recordIndex + 1}`;

  const csl: CslItemData = {
    id: mendeleyUuid ?? sourceRecordKey,
    type,
    title,
    author: authors.length > 0 ? authors : undefined,
    editor: editors.length > 0 ? editors : undefined,
    'container-title': containerTitle,
    'container-title-short': containerTitleShort,
    issued,
    DOI: doiInfo?.canonical,
    PMID: pmid ?? undefined,
    ISSN: issn,
    ISBN: isbn,
    URL: firstTagValue(tags, ['UR']),
    volume: firstTagValue(tags, ['VL']),
    issue: firstTagValue(tags, ['IS']),
    page,
    publisher: firstTagValue(tags, ['PB']),
    'publisher-place': firstTagValue(tags, ['CY']),
    edition: firstTagValue(tags, ['ET']),
    abstract: allTagValues(tags, ['AB', 'N2']).join('\n') || undefined,
  };

  return {
    csl,
    mendeley_uuid: mendeleyUuid,
    doi: doiInfo?.lowercase ?? null,
    pmid,
    source_record_key: sourceRecordKey,
    source_kind: 'ris',
    raw_metadata: { ...tags },
  };
}

/**
 * Parse an offline RIS export string into normalized CSL-JSON CanonicalReference records.
 */
export function parseRis(input: string): CanonicalReference[] {
  const cleaned = input.replace(/^\uFEFF/, '');
  const lines = cleaned.split(/\r?\n/);

  const records: CanonicalReference[] = [];
  let currentTags: Record<string, string[]> = {};
  let lastTag: string | null = null;

  const flush = (): void => {
    const built = buildRisRecord(currentTags, records.length);
    if (built) {
      records.push(built);
    }
    currentTags = {};
    lastTag = null;
  };

  for (const line of lines) {
    const match = line.match(RIS_LINE_REGEX);
    if (match) {
      const tag = match[1]!;
      const value = match[2] ?? '';
      if (tag === 'ER') {
        flush();
        continue;
      }
      if (tag === 'TY' && Object.keys(currentTags).length > 0) {
        flush();
      }
      if (!currentTags[tag]) {
        currentTags[tag] = [];
      }
      currentTags[tag]!.push(value.trim());
      lastTag = tag;
    } else if (lastTag && line.trim().length > 0) {
      // Multi-line continuation value
      const bucket = currentTags[lastTag]!;
      const prev = bucket[bucket.length - 1] ?? '';
      bucket[bucket.length - 1] = prev ? `${prev} ${line.trim()}` : line.trim();
    }
  }

  if (Object.keys(currentTags).length > 0) {
    flush();
  }

  return records;
}
