import type { ExtractedCitationItem, ExtractedCitationOccurrence } from '../extractor/index.js';
import { getReferenceYear, type CanonicalReference } from '../schema/index.js';
import {
  foldAndNormalize,
  journalSimilarity,
  surnameSimilarity,
  titleSimilarity,
} from './similarity.js';
import type {
  AmbiguityReason,
  CandidateMatchScore,
  FeatureScoreBreakdown,
  ItemReconciliationResult,
  MatchingProfile,
  OccurrenceReconciliationResult,
  ReconciliationStatus,
} from './types.js';

export interface ReconcileOptions {
  /** Maximum ranked candidates retained per item (default: 5) */
  topK?: number;
  /** Minimum score required to avoid UNMATCHED classification (default: 45) */
  minViableScore?: number;
  /** Profile A auto-approve threshold (default: 92) */
  profileAAutoApproveThreshold?: number;
  /** Profile B auto-approve threshold (default: 95) */
  profileBAutoApproveThreshold?: number;
  /** Minimum point lead required over 2nd-best candidate (default: 15) */
  minMarginOverSecond?: number;
}

const DEFAULT_OPTIONS: Required<ReconcileOptions> = {
  topK: 5,
  minViableScore: 45,
  profileAAutoApproveThreshold: 92,
  profileBAutoApproveThreshold: 95,
  minMarginOverSecond: 15,
};

function round2(n: number): number {
  return Math.round(n * 100) / 100;
}

function selectProfile(item: ExtractedCitationItem): MatchingProfile {
  if (item.enrichment?.title || item.enrichment?.doi) {
    return 'profile-a-enriched';
  }
  return 'profile-b-author-year';
}

function primaryAgentSimilarity(item: ExtractedCitationItem, ref: CanonicalReference): number {
  const firstAuthor = ref.csl.author?.[0];
  if (firstAuthor) {
    return surnameSimilarity(item.firstAuthorSurname, firstAuthor);
  }

  const firstEditor = ref.csl.editor?.[0];
  const editorSim = firstEditor ? surnameSimilarity(item.firstAuthorSurname, firstEditor) : 0;

  // Support anonymous / title-cited works (e.g., "(Logistics 4.0, 2022)") where CSL substitutes title
  let titleAsAgentSim = 0;
  if (ref.csl.title) {
    const normQuery = foldAndNormalize(item.firstAuthorSurname);
    const normFull = foldAndNormalize(ref.csl.title);
    const normShort = foldAndNormalize(ref.csl.title.split(/[:–—\-]/)[0] ?? '');
    if (normQuery && (normQuery === normFull || (normShort.length >= 4 && normQuery === normShort))) {
      titleAsAgentSim = 1.0;
    } else if (normQuery.length >= 5 && normFull.startsWith(`${normQuery} `)) {
      titleAsAgentSim = 0.98;
    } else if (normQuery.length >= 4) {
      titleAsAgentSim = titleSimilarity(item.firstAuthorSurname, ref.csl.title) * 0.9;
    }
  }

  return Math.max(editorSim, titleAsAgentSim);
}

function scoreCoAuthors(item: ExtractedCitationItem, ref: CanonicalReference): number {
  const authors = ref.csl.author ?? [];
  const refCount = authors.length;

  if (refCount === 0) {
    const editorCount = ref.csl.editor?.length ?? 0;
    if (!item.hasEtAl && item.coAuthorSurnames.length === 0) {
      return editorCount <= 1 ? 1.0 : 0.25;
    }
    return 0.25;
  }

  if (!item.hasEtAl && item.coAuthorSurnames.length === 0) {
    return refCount === 1 ? 1.0 : 0.25;
  }

  if (!item.hasEtAl && item.coAuthorSurnames.length >= 1) {
    if (refCount <= 1) return 0.1;
    let sum = 0;
    for (let i = 0; i < item.coAuthorSurnames.length; i += 1) {
      const target = item.coAuthorSurnames[i]!;
      const refAuthor = authors[i + 1];
      sum += refAuthor ? surnameSimilarity(target, refAuthor) : 0;
    }
    const avg = sum / item.coAuthorSurnames.length;
    const countFactor = refCount === 1 + item.coAuthorSurnames.length ? 1.0 : 0.4;
    return avg * countFactor;
  }

  // item.hasEtAl === true
  let etAlScore = refCount >= 3 ? 1.0 : refCount === 2 ? 0.6 : 0.0;
  if (item.coAuthorSurnames.length >= 1 && authors[1]) {
    const secondSim = surnameSimilarity(item.coAuthorSurnames[0]!, authors[1]);
    etAlScore = (etAlScore + secondSim) / 2;
  }
  return etAlScore;
}

function scoreYear(itemYear: number, refYear: number | null): {
  sim: number;
  mismatch: boolean;
} {
  if (refYear === null) {
    return { sim: 0, mismatch: true };
  }
  if (refYear === itemYear) {
    return { sim: 1.0, mismatch: false };
  }
  if (Math.abs(refYear - itemYear) === 1) {
    return { sim: 0.5, mismatch: true };
  }
  return { sim: 0.0, mismatch: true };
}

function renormalizeFeatures(
  entries: Array<{
    feature: FeatureScoreBreakdown['feature'];
    baseWeight: number;
    rawSimilarity: number;
  }>,
): { score: number; breakdown: FeatureScoreBreakdown[] } {
  const totalWeight = entries.reduce((acc, e) => acc + e.baseWeight, 0);
  if (totalWeight <= 0) {
    return { score: 0, breakdown: [] };
  }

  let weightedSum = 0;
  const breakdown: FeatureScoreBreakdown[] = entries.map((entry) => {
    const renormalizedWeight = entry.baseWeight / totalWeight;
    const weightedPoints = renormalizedWeight * entry.rawSimilarity * 100;
    weightedSum += weightedPoints;
    return {
      feature: entry.feature,
      baseWeight: entry.baseWeight,
      renormalizedWeight: round2(renormalizedWeight),
      rawSimilarity: round2(entry.rawSimilarity),
      weightedPoints: round2(weightedPoints),
    };
  });

  return { score: round2(Math.min(100, Math.max(0, weightedSum))), breakdown };
}

/**
 * Score a single `(ExtractedCitationItem, CanonicalReference)` pair using SDD Section 6.3
 * feature-aware dynamic renormalization.
 */
export function scoreCandidate(
  item: ExtractedCitationItem,
  ref: CanonicalReference,
): CandidateMatchScore {
  const profile = selectProfile(item);
  const sFirstAuthor = primaryAgentSimilarity(item, ref);
  const sCoAuthors = scoreCoAuthors(item, ref);
  const refYear = getReferenceYear(ref.csl);
  const { sim: sYear, mismatch: yearMismatch } = scoreYear(item.year, refYear);

  const minedDoi = item.enrichment?.doi ?? null;
  const refDoi = ref.doi ?? null;
  const doiExactMatch = Boolean(minedDoi && refDoi && minedDoi === refDoi);
  const doiConflict = Boolean(minedDoi && refDoi && minedDoi !== refDoi);

  if (profile === 'profile-a-enriched') {
    const activeFeatures: Array<{
      feature: FeatureScoreBreakdown['feature'];
      baseWeight: number;
      rawSimilarity: number;
    }> = [];

    if (item.enrichment?.title) {
      activeFeatures.push({
        feature: 'title',
        baseWeight: 0.4,
        rawSimilarity: titleSimilarity(item.enrichment.title, ref.csl.title),
      });
    }

    activeFeatures.push({
      feature: 'authors',
      baseWeight: 0.3,
      rawSimilarity: sFirstAuthor * 0.7 + sCoAuthors * 0.3,
    });

    activeFeatures.push({
      feature: 'year',
      baseWeight: 0.2,
      rawSimilarity: sYear,
    });

    // Never penalize missing journal on either query or candidate
    const hasRefJournal = Boolean(
      ref.csl['container-title']?.trim() || ref.csl['container-title-short']?.trim(),
    );
    if (item.enrichment?.journal && hasRefJournal) {
      activeFeatures.push({
        feature: 'journal',
        baseWeight: 0.1,
        rawSimilarity: journalSimilarity(
          item.enrichment.journal,
          ref.csl['container-title'],
          ref.csl['container-title-short'],
        ),
      });
    }

    const renorm = renormalizeFeatures(activeFeatures);
    let finalScore = renorm.score;

    // DOI Gate (hard boost on exact match without year/author conflict; penalty on conflict)
    if (doiExactMatch && !yearMismatch && sFirstAuthor >= 0.75) {
      finalScore = Math.max(finalScore, 98.5);
    } else if (doiConflict) {
      finalScore = Math.max(0, finalScore - 25);
    }

    return {
      reference: ref,
      profile,
      score: round2(finalScore),
      doiExactMatch,
      doiConflict,
      yearMismatch,
      featureBreakdown: renorm.breakdown,
    };
  }

  // Profile B: Author-Year Only
  const renorm = renormalizeFeatures([
    { feature: 'firstAuthor', baseWeight: 0.5, rawSimilarity: sFirstAuthor },
    { feature: 'coAuthors', baseWeight: 0.2, rawSimilarity: sCoAuthors },
    { feature: 'year', baseWeight: 0.3, rawSimilarity: sYear },
  ]);

  return {
    reference: ref,
    profile,
    score: renorm.score,
    doiExactMatch,
    doiConflict,
    yearMismatch,
    featureBreakdown: renorm.breakdown,
  };
}

/**
 * Reconcile a single extracted citation item against a reference collection,
 * applying candidate blocking, dynamic renormalized scoring, uniqueness gate,
 * and global conflict gates.
 */
export function reconcileCitationItem(
  item: ExtractedCitationItem,
  itemIndex: number,
  references: CanonicalReference[],
  options?: ReconcileOptions,
): ItemReconciliationResult {
  const opts = { ...DEFAULT_OPTIONS, ...options };
  const profile = selectProfile(item);

  // Count strict surname/organization/title + year matches across the collection for Profile B Uniqueness Gate
  const collectionSurnameYearMatchCount = references.filter((ref) => {
    return (
      getReferenceYear(ref.csl) === item.year && primaryAgentSimilarity(item, ref) >= 0.98
    );
  }).length;

  // Candidate blocking: keep all when collection <= 500, else filter by DOI exact match or primary agent similarity >= 0.55
  const blocked =
    references.length <= 500
      ? references
      : references.filter((ref) => {
          if (item.enrichment?.doi && ref.doi && item.enrichment.doi === ref.doi) {
            return true;
          }
          return primaryAgentSimilarity(item, ref) >= 0.55;
        });

  const scored = blocked
    .map((ref) => scoreCandidate(item, ref))
    .sort((a, b) => b.score - a.score);

  const candidates = scored.slice(0, opts.topK);
  const topCandidate = candidates[0] ?? null;

  if (!topCandidate || topCandidate.score < opts.minViableScore) {
    return {
      itemIndex,
      extractedItem: item,
      profile,
      status: 'UNMATCHED',
      topCandidate: null,
      candidates,
      marginOverSecond: null,
      collectionSurnameYearMatchCount,
      reasons: ['no-viable-candidate'],
    };
  }

  const secondCandidate = scored[1] ?? null;
  const marginOverSecond = secondCandidate
    ? round2(topCandidate.score - secondCandidate.score)
    : null;

  const reasons: AmbiguityReason[] = [];

  if (topCandidate.doiConflict) {
    reasons.push('doi-conflict');
  }
  if (topCandidate.yearMismatch) {
    reasons.push('year-mismatch');
  }
  if (item.bibliographyCollision) {
    reasons.push('manuscript-bibliography-collision');
  }
  if (marginOverSecond !== null && marginOverSecond < opts.minMarginOverSecond) {
    reasons.push('margin-below-15');
  }

  if (profile === 'profile-a-enriched') {
    if (topCandidate.score < opts.profileAAutoApproveThreshold) {
      reasons.push('below-auto-approve-threshold');
    }
  } else {
    if (collectionSurnameYearMatchCount > 1) {
      reasons.push('multiple-collection-candidates-same-author-year');
    } else if (collectionSurnameYearMatchCount === 0) {
      reasons.push('below-auto-approve-threshold');
    }
    if (topCandidate.score < opts.profileBAutoApproveThreshold && !reasons.includes('below-auto-approve-threshold')) {
      reasons.push('below-auto-approve-threshold');
    }
  }

  const status: ReconciliationStatus = reasons.length === 0 ? 'AUTO_APPROVED' : 'AMBIGUOUS';

  return {
    itemIndex,
    extractedItem: item,
    profile,
    status,
    topCandidate,
    candidates,
    marginOverSecond,
    collectionSurnameYearMatchCount,
    reasons,
  };
}

/**
 * Reconcile all extracted citation occurrences in a manuscript against a reference collection.
 */
export function reconcileCitations(
  occurrences: ExtractedCitationOccurrence[],
  references: CanonicalReference[],
  options?: ReconcileOptions,
): OccurrenceReconciliationResult[] {
  return occurrences.map((occurrence) => {
    const itemResults = occurrence.items.map((item, idx) =>
      reconcileCitationItem(item, idx, references, options),
    );

    let overallStatus: ReconciliationStatus;
    if (itemResults.length > 0 && itemResults.every((r) => r.status === 'AUTO_APPROVED')) {
      overallStatus = 'AUTO_APPROVED';
    } else if (itemResults.every((r) => r.status === 'UNMATCHED')) {
      overallStatus = 'UNMATCHED';
    } else {
      overallStatus = 'AMBIGUOUS';
    }

    return {
      occurrence,
      overallStatus,
      itemResults,
    };
  });
}
