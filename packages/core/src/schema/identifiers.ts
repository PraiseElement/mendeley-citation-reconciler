import type { CslName } from './csl.js';

const DOI_PREFIX_REGEX = /^(?:https?:\/\/(?:dx\.)?doi\.org\/|doi:\s*)/i;
const DOI_VALID_REGEX = /^10\.\d{4,9}\/\S+$/i;
const UUID_REGEX = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;

const MULTI_WORD_PARTICLES = [
  'van der',
  'van den',
  'van de',
  'von der',
  'von dem',
  'de la',
  'de las',
  'de los',
  'del la',
];

const SINGLE_WORD_PARTICLES = new Set([
  'van',
  'von',
  'vander',
  'de',
  'del',
  'della',
  'der',
  'den',
  'di',
  'du',
  'da',
  'dos',
  'das',
  'la',
  'le',
  'st.',
  'st',
  'ten',
  'ter',
]);

const INSTITUTIONAL_STRICT_NOUNS = new Set([
  'commission',
  'organization',
  'organisation',
  'organizations',
  'organisations',
  'association',
  'associations',
  'institute',
  'institutes',
  'institution',
  'institutions',
  'foundation',
  'authority',
  'authorities',
  'agency',
  'agencies',
  'department',
  'departments',
  'ministry',
  'ministries',
  'council',
  'committee',
  'committees',
  'bureau',
  'federation',
  'parliament',
  'government',
  'corporation',
  'company',
  'ltd',
  'plc',
  'inc',
  'llp',
  'gmbh',
  'consortium',
  'administration',
  'directorate',
  'observatory',
  'laboratory',
  'laboratories',
  'pharmacy',
  'pharmaceutical',
  'pharmaceuticals',
  'healthcare',
  'medicines',
  'hospital',
  'hospitals',
  'logistics',
  'regulatory',
  'statistics',
  'taskforce',
]);

const INSTITUTIONAL_CONTEXT_WORDS = new Set([
  ...INSTITUTIONAL_STRICT_NOUNS,
  'board',
  'office',
  'service',
  'services',
  'system',
  'systems',
  'center',
  'centre',
  'centers',
  'centres',
  'college',
  'university',
  'academy',
  'society',
  'union',
  'nations',
  'group',
  'trust',
  'network',
  'alliance',
  'coalition',
  'forum',
  'bank',
  'court',
  'executive',
  'health',
  'medicine',
  'medical',
  'clinic',
  'england',
  'scotland',
  'wales',
  'ireland',
  'britain',
  'british',
  'european',
  'national',
  'international',
  'world',
  'global',
  'federal',
  'royal',
  'public',
  'community',
  'digital',
  'supply',
  'industry',
  'industrial',
  'commerce',
  'trade',
  'treasury',
  'standards',
  'regulation',
  'policy',
  'research',
  'press',
  'publications',
]);

const KNOWN_TWO_LETTER_ACRONYMS = new Set([
  'UK',
  'EU',
  'US',
  'UN',
  'HM',
  'EC',
  'AI',
  'IT',
  'BI',
  'GP',
]);

/**
 * Detect whether a comma-less multi-word author string represents an institutional,
 * corporate, government, or title-like entity (e.g. "European Commission", "NHS England",
 * "Community Pharmacy England", "World Health Organization", "Boots UK") rather than a
 * personal "Given Family" human name.
 */
export function isInstitutionalAuthorName(rawName: string): boolean {
  const trimmed = rawName.trim().replace(/\s+/g, ' ');
  if (!trimmed || trimmed.includes(',')) return false;

  const tokens = trimmed.split(' ');
  if (tokens.length < 2) return false;

  // Digit-bearing corporate or report names (e.g., "Logistics 4.0", "GS1 UK")
  if (/\d/.test(trimmed)) return true;

  const cleanedTokens = tokens.map((t) => t.replace(/^[^A-Za-z0-9]+|[^A-Za-z0-9]+$/g, ''));
  const lowerTokens = cleanedTokens.map((t) => t.toLowerCase());

  // Strict organizational head nouns never appear as personal Given+Family names
  if (lowerTokens.some((t) => INSTITUTIONAL_STRICT_NOUNS.has(t))) {
    return true;
  }

  // Acronym tokens (e.g. "NHS England", "WHO Europe", "Boots UK", "HM Government")
  for (let i = 0; i < cleanedTokens.length; i += 1) {
    const tok = cleanedTokens[i]!;
    if (/^[A-Z]{3,}$/.test(tok)) return true;
    if (KNOWN_TWO_LETTER_ACRONYMS.has(tok)) return true;
    if (i === 0 && /^[A-Z]{2,}$/.test(tok) && !tokens[i]!.endsWith('.')) return true;
  }

  // Prepositional institutional connectors ("Bank of England", "Center for Disease Control")
  for (let i = 1; i < lowerTokens.length - 1; i += 1) {
    const lw = lowerTokens[i]!;
    if ((lw === 'of' || lw === 'for') && !SINGLE_WORD_PARTICLES.has(lw)) {
      return true;
    }
  }

  // Require >= 2 context institutional words when one word alone could be a human surname
  // (e.g. "John England" has only 1 context word -> false; "Community Pharmacy England" or
  // "World Health" or "National Bank" has >= 2 -> true)
  const contextHits = lowerTokens.filter((t) => INSTITUTIONAL_CONTEXT_WORDS.has(t)).length;
  if (contextHits >= 2) {
    return true;
  }

  return false;
}

/**
 * Normalize a DOI string by stripping URL/prefix wrappers and trailing punctuation.
 */
export function normalizeDoi(
  raw?: string | null,
): { canonical: string; lowercase: string } | null {
  if (!raw) return null;
  let cleaned = raw.trim().replace(DOI_PREFIX_REGEX, '').trim();
  cleaned = cleaned.replace(/[.,;)\]]+$/, '');
  if (!DOI_VALID_REGEX.test(cleaned)) {
    return null;
  }
  return {
    canonical: cleaned,
    lowercase: cleaned.toLowerCase(),
  };
}

/**
 * Normalize a PubMed ID string (e.g., "PMID: 12345678" -> "12345678").
 */
export function normalizePmid(raw?: string | null): string | null {
  if (!raw) return null;
  const cleaned = raw.trim().replace(/^pmid\s*:?\s*/i, '').trim();
  return /^\d+$/.test(cleaned) ? cleaned : null;
}

/**
 * Validate and lowercase an RFC 4122 UUID string (returns null if invalid).
 */
export function extractValidUuid(raw?: string | null): string | null {
  if (!raw) return null;
  const cleaned = raw.trim().replace(/^\{|\}$/g, '');
  return UUID_REGEX.test(cleaned) ? cleaned.toLowerCase() : null;
}

/**
 * Split a surname string into optional non-dropping particle + family surname
 * matching Mendeley Cite's CSL-JSON name representation (e.g., "Vander Heiden" -> particle "Vander", family "Heiden").
 */
export function splitSurnameParticle(surname: string): {
  nonDroppingParticle: string;
  family: string;
} {
  const normalized = surname.trim().replace(/\s+/g, ' ');
  if (!normalized) {
    return { nonDroppingParticle: '', family: '' };
  }

  const lower = normalized.toLowerCase();
  for (const multi of MULTI_WORD_PARTICLES) {
    if (lower.startsWith(`${multi} `) && normalized.length > multi.length + 1) {
      return {
        nonDroppingParticle: normalized.slice(0, multi.length),
        family: normalized.slice(multi.length + 1).trim(),
      };
    }
  }

  const parts = normalized.split(' ');
  if (parts.length > 1 && parts[0]) {
    const firstLower = parts[0].toLowerCase();
    if (SINGLE_WORD_PARTICLES.has(firstLower)) {
      return {
        nonDroppingParticle: parts[0],
        family: parts.slice(1).join(' '),
      };
    }
    if (firstLower.startsWith('al-') && firstLower.length > 3) {
      return { nonDroppingParticle: '', family: normalized };
    }
  }

  return { nonDroppingParticle: '', family: normalized };
}

/**
 * Parse a raw author string ("Last, First", "von Last, Jr., First", or "First Last")
 * into canonical CSL-JSON CslName fields.
 */
export function parseAuthorFullName(rawName: string): CslName {
  const trimmed = rawName.trim().replace(/\s+/g, ' ');
  if (!trimmed) {
    return { literal: '' };
  }

  if (trimmed.includes(',')) {
    const segments = trimmed.split(',').map((s) => s.trim());
    const rawSurname = segments[0] ?? '';
    let suffix = '';
    let given = '';

    if (segments.length >= 3) {
      suffix = segments[1] ?? '';
      given = segments.slice(2).join(' ').trim();
    } else {
      given = segments[1] ?? '';
    }

    const { nonDroppingParticle, family } = splitSurnameParticle(rawSurname);
    const result: CslName = {
      family,
      given,
      'parse-names': false,
      'dropping-particle': '',
      'non-dropping-particle': nonDroppingParticle,
    };
    if (suffix) {
      result.suffix = suffix;
    }
    return result;
  }

  const tokens = trimmed.split(' ');
  if (tokens.length === 1) {
    return {
      family: tokens[0],
      given: '',
      'parse-names': false,
      'dropping-particle': '',
      'non-dropping-particle': '',
    };
  }

  if (isInstitutionalAuthorName(trimmed)) {
    return { literal: trimmed };
  }

  // Check if a particle starts before the final family token in "Given Particle Family"
  const lastIdx = tokens.length - 1;
  let particleStart = -1;
  for (let i = 1; i < lastIdx; i += 1) {
    const twoWords =
      i + 1 < lastIdx ? `${tokens[i]!.toLowerCase()} ${tokens[i + 1]!.toLowerCase()}` : '';
    if (twoWords && MULTI_WORD_PARTICLES.includes(twoWords)) {
      particleStart = i;
      break;
    }
    if (SINGLE_WORD_PARTICLES.has(tokens[i]!.toLowerCase())) {
      particleStart = i;
      break;
    }
  }

  if (particleStart !== -1) {
    const given = tokens.slice(0, particleStart).join(' ');
    const surnameSlice = tokens.slice(particleStart).join(' ');
    const { nonDroppingParticle, family } = splitSurnameParticle(surnameSlice);
    return {
      family,
      given,
      'parse-names': false,
      'dropping-particle': '',
      'non-dropping-particle': nonDroppingParticle,
    };
  }

  return {
    family: tokens[lastIdx],
    given: tokens.slice(0, lastIdx).join(' '),
    'parse-names': false,
    'dropping-particle': '',
    'non-dropping-particle': '',
  };
}
