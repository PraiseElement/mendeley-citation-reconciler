import type { ExtractedCitationItem, ExtractedCitationOccurrence } from '../extractor/index.js';
import type { CanonicalReference } from '../schema/index.js';

export type MatchingProfile = 'profile-a-enriched' | 'profile-b-author-year';

export type ReconciliationStatus = 'AUTO_APPROVED' | 'AMBIGUOUS' | 'UNMATCHED';

export type AmbiguityReason =
  | 'doi-conflict'
  | 'year-mismatch'
  | 'margin-below-15'
  | 'multiple-collection-candidates-same-author-year'
  | 'manuscript-bibliography-collision'
  | 'below-auto-approve-threshold'
  | 'no-viable-candidate';

export interface FeatureScoreBreakdown {
  feature: 'title' | 'authors' | 'year' | 'journal' | 'firstAuthor' | 'coAuthors';
  baseWeight: number;
  renormalizedWeight: number;
  rawSimilarity: number; // 0..1
  weightedPoints: number; // 0..100 contribution
}

export interface CandidateMatchScore {
  reference: CanonicalReference;
  profile: MatchingProfile;
  score: number; // 0..100 rounded to 2 decimals
  doiExactMatch: boolean;
  doiConflict: boolean;
  yearMismatch: boolean;
  featureBreakdown: FeatureScoreBreakdown[];
}

export interface ItemReconciliationResult {
  itemIndex: number;
  extractedItem: ExtractedCitationItem;
  profile: MatchingProfile;
  status: ReconciliationStatus;
  topCandidate: CandidateMatchScore | null;
  candidates: CandidateMatchScore[]; // top-K ranked descending
  marginOverSecond: number | null;
  collectionSurnameYearMatchCount: number;
  reasons: AmbiguityReason[];
}

export interface OccurrenceReconciliationResult {
  occurrence: ExtractedCitationOccurrence;
  overallStatus: ReconciliationStatus;
  itemResults: ItemReconciliationResult[];
}
