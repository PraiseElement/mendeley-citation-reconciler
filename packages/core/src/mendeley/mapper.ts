import {
  extractValidUuid,
  isInstitutionalAuthorName,
  normalizeDoi,
  normalizePmid,
  splitSurnameParticle,
  type CanonicalReference,
  type CslDate,
  type CslItemData,
  type CslItemType,
  type CslName,
} from '../schema/index.js';
import type { MendeleyApiDocument, MendeleyApiPerson } from './types.js';

const MENDELEY_TYPE_MAP: Record<string, CslItemType> = {
  journal: 'article-journal',
  article: 'article',
  magazine_article: 'article-magazine',
  newspaper_article: 'article-newspaper',
  book: 'book',
  book_section: 'chapter',
  conference_proceedings: 'paper-conference',
  thesis: 'thesis',
  report: 'report',
  working_paper: 'report',
  web_page: 'webpage',
  patent: 'patent',
  statute: 'legislation',
  case: 'legal_case',
  bill: 'bill',
  hearing: 'bill',
  encyclopedia_article: 'entry-encyclopedia',
  film: 'motion_picture',
  television_broadcast: 'broadcast',
  computer_program: 'software',
  generic: 'article',
};

/**
 * Map a Mendeley REST API document type string to standard CSL-JSON item type.
 */
export function mapMendeleyTypeToCsl(mendeleyType?: string): CslItemType {
  if (!mendeleyType) return 'article';
  return MENDELEY_TYPE_MAP[mendeleyType.toLowerCase()] ?? 'article';
}

/**
 * Map a Mendeley API person object (`{ first_name, last_name }`) to Mendeley Cite's
 * CSL-JSON name representation (including non-dropping particles).
 */
export function mapMendeleyPersonToCsl(person: MendeleyApiPerson): CslName {
  const rawLast = person.last_name?.trim() ?? '';
  const rawFirst = person.first_name?.trim() ?? '';

  if (!rawFirst && rawLast && isInstitutionalAuthorName(rawLast)) {
    return { literal: rawLast };
  }
  if (rawFirst && rawLast) {
    const combined = `${rawFirst} ${rawLast}`.replace(/\s+/g, ' ').trim();
    if (isInstitutionalAuthorName(combined)) {
      return { literal: combined };
    }
  }

  const { nonDroppingParticle, family } = splitSurnameParticle(rawLast);

  return {
    family: family || rawLast,
    given: rawFirst,
    'parse-names': false,
    'dropping-particle': '',
    'non-dropping-particle': nonDroppingParticle,
  };
}

function buildCslIssuedDate(doc: MendeleyApiDocument): CslDate | undefined {
  if (typeof doc.year !== 'number' || !Number.isFinite(doc.year)) {
    return undefined;
  }
  const parts: number[] = [Math.trunc(doc.year)];
  if (typeof doc.month === 'number' && doc.month >= 1 && doc.month <= 12) {
    parts.push(Math.trunc(doc.month));
    if (typeof doc.day === 'number' && doc.day >= 1 && doc.day <= 31) {
      parts.push(Math.trunc(doc.day));
    }
  }
  return { 'date-parts': [parts] };
}

/**
 * Normalize a Mendeley REST API `/documents` payload into CanonicalReference + CSL-JSON.
 */
export function mapMendeleyDocumentToCanonical(
  doc: MendeleyApiDocument,
  options?: { folderIds?: string[] },
): CanonicalReference {
  const mendeleyUuid = extractValidUuid(doc.id) ?? doc.id;
  const doiInfo = normalizeDoi(doc.identifiers?.doi);
  const pmid = normalizePmid(doc.identifiers?.pmid);
  const issued = buildCslIssuedDate(doc);

  const csl: CslItemData = {
    id: mendeleyUuid,
    type: mapMendeleyTypeToCsl(doc.type),
    title: doc.title?.trim() || undefined,
    author: doc.authors?.map(mapMendeleyPersonToCsl),
    editor: doc.editors?.map(mapMendeleyPersonToCsl),
    'container-title': doc.source?.trim() || undefined,
    'container-title-short': doc.source_short?.trim() || undefined,
    issued,
    DOI: doiInfo?.canonical,
    PMID: pmid ?? undefined,
    PMCID: doc.identifiers?.pmcid?.trim() || undefined,
    ISSN: doc.identifiers?.issn?.trim() || undefined,
    ISBN: doc.identifiers?.isbn?.trim() || undefined,
    URL: doc.websites?.[0]?.trim() || undefined,
    volume: doc.volume?.trim() || undefined,
    issue: doc.issue?.trim() || undefined,
    page: doc.pages?.trim() || undefined,
    publisher: doc.publisher?.trim() || undefined,
    'publisher-place': doc.city?.trim() || undefined,
    edition: doc.edition?.trim() || undefined,
    abstract: doc.abstract || undefined,
  };

  const folderIds = options?.folderIds ?? doc.folder_uuids;

  return {
    csl,
    mendeley_uuid: mendeleyUuid,
    doi: doiInfo?.lowercase ?? null,
    pmid,
    source_record_key: mendeleyUuid,
    source_kind: 'mendeley-api',
    folder_ids: folderIds && folderIds.length > 0 ? [...folderIds] : undefined,
    group_id: doc.group_id ?? null,
    raw_metadata: { ...doc },
  };
}
