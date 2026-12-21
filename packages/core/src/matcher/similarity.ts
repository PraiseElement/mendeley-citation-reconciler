import { getReferenceFullSurname, type CslName } from '../schema/index.js';

const TITLE_STOPWORDS = new Set([
  'the',
  'and',
  'for',
  'with',
  'from',
  'into',
  'that',
  'this',
  'over',
  'under',
  'about',
  'using',
  'via',
  'based',
  'towards',
  'toward',
  'among',
  'between',
  'across',
]);

/**
 * Fold Unicode diacritics, lowercase, and collapse punctuation/whitespace.
 */
export function foldAndNormalize(text: string): string {
  return text
    .normalize('NFD')
    .replace(/\p{M}/gu, '')
    .toLowerCase()
    .replace(/[’']/g, "'")
    .replace(/[^\p{L}\p{N}\s']/gu, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

/**
 * Standard Levenshtein edit distance normalized to `[0, 1]` similarity.
 */
export function normalizedLevenshteinSimilarity(a: string, b: string): number {
  if (a === b) return 1;
  if (!a.length || !b.length) return 0;

  const prev = new Int32Array(b.length + 1);
  const curr = new Int32Array(b.length + 1);
  for (let j = 0; j <= b.length; j += 1) {
    prev[j] = j;
  }

  for (let i = 1; i <= a.length; i += 1) {
    curr[0] = i;
    const ca = a.charCodeAt(i - 1);
    for (let j = 1; j <= b.length; j += 1) {
      const cost = ca === b.charCodeAt(j - 1) ? 0 : 1;
      const del = prev[j]! + 1;
      const ins = curr[j - 1]! + 1;
      const sub = prev[j - 1]! + cost;
      curr[j] = del < ins ? (del < sub ? del : sub) : ins < sub ? ins : sub;
    }
    for (let j = 0; j <= b.length; j += 1) {
      prev[j] = curr[j]!;
    }
  }

  const distance = prev[b.length]!;
  return 1 - distance / Math.max(a.length, b.length);
}

/**
 * Jaro-Winkler similarity in `[0, 1]`.
 */
export function jaroWinklerSimilarity(a: string, b: string): number {
  if (a === b) return 1;
  const lenA = a.length;
  const lenB = b.length;
  if (lenA === 0 || lenB === 0) return 0;

  const matchDistance = Math.max(0, Math.floor(Math.max(lenA, lenB) / 2) - 1);
  const aMatched = new Uint8Array(lenA);
  const bMatched = new Uint8Array(lenB);

  let matches = 0;
  for (let i = 0; i < lenA; i += 1) {
    const start = Math.max(0, i - matchDistance);
    const end = Math.min(i + matchDistance + 1, lenB);
    for (let j = start; j < end; j += 1) {
      if (bMatched[j]) continue;
      if (a[i] !== b[j]) continue;
      aMatched[i] = 1;
      bMatched[j] = 1;
      matches += 1;
      break;
    }
  }

  if (matches === 0) return 0;

  let t = 0;
  let k = 0;
  for (let i = 0; i < lenA; i += 1) {
    if (!aMatched[i]) continue;
    while (!bMatched[k]) k += 1;
    if (a[i] !== b[k]) t += 1;
    k += 1;
  }

  const transpositions = t / 2;
  const jaro =
    (matches / lenA + matches / lenB + (matches - transpositions) / matches) / 3;

  let prefix = 0;
  const maxPrefix = Math.min(4, lenA, lenB);
  for (let i = 0; i < maxPrefix; i += 1) {
    if (a[i] === b[i]) prefix += 1;
    else break;
  }

  return jaro + prefix * 0.1 * (1 - jaro);
}

function getInstitutionalAcronym(name: string): string {
  return name
    .split(/\s+/)
    .filter((w) => w.length > 0 && /^\p{Lu}/u.test(w))
    .map((w) => w[0]!.toLowerCase())
    .join('');
}

/**
 * Compare an extracted author surname against a CSL-JSON author name,
 * handling diacritics, particles ("Vander Heiden"), and institutional acronyms ("WHO").
 */
export function surnameSimilarity(extractedSurname: string, refName: CslName): number {
  const normQuery = foldAndNormalize(extractedSurname);
  if (!normQuery) return 0;

  const fullSurname = getReferenceFullSurname(refName);
  const familyOnly = refName.family ?? '';
  const literal = refName.literal ?? '';
  const givenPlusFamily = [refName.given?.trim() ?? '', fullSurname]
    .filter((s) => s.length > 0)
    .join(' ');

  const rawCandidateList = normQuery.includes(' ')
    ? [literal, givenPlusFamily, fullSurname, familyOnly]
    : [fullSurname, familyOnly, literal];

  const candidates = rawCandidateList
    .map(foldAndNormalize)
    .filter((s) => s.length > 0);

  let best = 0;
  for (const cand of candidates) {
    if (normQuery === cand) return 1;
    // Check institutional acronym match (e.g. "WHO" -> "World Health Organization")
    const rawTarget = literal || fullSurname;
    if (
      /^[a-z]{2,6}$/.test(normQuery) &&
      rawTarget.includes(' ') &&
      getInstitutionalAcronym(rawTarget) === normQuery
    ) {
      best = Math.max(best, 0.98);
      continue;
    }

    const lev = normalizedLevenshteinSimilarity(normQuery, cand);
    const jw = jaroWinklerSimilarity(normQuery, cand);
    // Keep 1-char typos below 0.95 so Profile B routes typos to human review while ranking #1
    const score = Math.max(lev, jw * 0.95);
    if (score > best) best = score;
  }

  return best;
}

function charBigramDice(a: string, b: string): number {
  if (a === b) return 1;
  if (a.length < 2 || b.length < 2) return 0;

  const bigramsA = new Map<string, number>();
  for (let i = 0; i < a.length - 1; i += 1) {
    const bg = a.slice(i, i + 2);
    bigramsA.set(bg, (bigramsA.get(bg) ?? 0) + 1);
  }

  let intersection = 0;
  for (let i = 0; i < b.length - 1; i += 1) {
    const bg = b.slice(i, i + 2);
    const count = bigramsA.get(bg) ?? 0;
    if (count > 0) {
      intersection += 1;
      bigramsA.set(bg, count - 1);
    }
  }

  return (2 * intersection) / (a.length - 1 + (b.length - 1));
}

function contentTokens(text: string): string[] {
  return foldAndNormalize(text)
    .split(' ')
    .filter((t) => t.length >= 2 && !TITLE_STOPWORDS.has(t));
}

function tokenF1(aTokens: string[], bTokens: string[]): number {
  if (aTokens.length === 0 || bTokens.length === 0) return 0;
  const setA = new Set(aTokens);
  const setB = new Set(bTokens);
  let overlap = 0;
  for (const t of setA) {
    if (setB.has(t)) overlap += 1;
  }
  const precision = overlap / setA.size;
  const recall = overlap / setB.size;
  return precision + recall === 0 ? 0 : (2 * precision * recall) / (precision + recall);
}

/**
 * Similarity between a bibliography-mined title and a candidate CSL title (`[0, 1]`).
 */
export function titleSimilarity(minedTitle: string, refTitle?: string): number {
  if (!refTitle) return 0;
  const aNorm = foldAndNormalize(minedTitle);
  const bNorm = foldAndNormalize(refTitle);
  if (!aNorm || !bNorm) return 0;
  if (aNorm === bNorm) return 1;

  const f1 = tokenF1(contentTokens(minedTitle), contentTokens(refTitle));
  const dice = charBigramDice(aNorm, bNorm);
  let score = f1 * 0.65 + dice * 0.35;

  // Main title before colon match boost (e.g. subtitle omitted in one record)
  const aMain = foldAndNormalize(minedTitle.split(':')[0] ?? '');
  const bMain = foldAndNormalize(refTitle.split(':')[0] ?? '');
  if (aMain.length >= 12 && aMain === bMain) {
    score = Math.max(score, 0.92);
  }

  return Math.min(1, score);
}

function isoAbbreviationMatches(shortText: string, fullText: string): boolean {
  const shortTokens = contentTokens(shortText);
  const fullTokens = contentTokens(fullText);
  if (shortTokens.length === 0 || fullTokens.length === 0) return false;
  if (shortTokens.length > fullTokens.length) return false;

  let fi = 0;
  for (const st of shortTokens) {
    let matched = false;
    while (fi < fullTokens.length) {
      const ft = fullTokens[fi]!;
      fi += 1;
      if (ft.startsWith(st)) {
        matched = true;
        break;
      }
    }
    if (!matched) return false;
  }
  return true;
}

/**
 * Compare a mined journal title against candidate `container-title` and `container-title-short`,
 * supporting ISO-4 abbreviation alignment (e.g. "J. Comput. Chem." vs "Journal of Computational Chemistry").
 */
export function journalSimilarity(
  minedJournal: string,
  containerTitle?: string,
  containerTitleShort?: string,
): number {
  const aNorm = foldAndNormalize(minedJournal);
  if (!aNorm) return 0;

  const targets = [containerTitle, containerTitleShort].filter(
    (t): t is string => Boolean(t && t.trim().length > 0),
  );
  if (targets.length === 0) return 0;

  let best = 0;
  for (const target of targets) {
    const bNorm = foldAndNormalize(target);
    if (!bNorm) continue;
    if (aNorm === bNorm) return 1;

    if (isoAbbreviationMatches(minedJournal, target) || isoAbbreviationMatches(target, minedJournal)) {
      best = Math.max(best, 0.95);
      continue;
    }

    const f1 = tokenF1(contentTokens(minedJournal), contentTokens(target));
    const dice = charBigramDice(aNorm, bNorm);
    best = Math.max(best, f1 * 0.6 + dice * 0.4);
  }

  return Math.min(1, best);
}
