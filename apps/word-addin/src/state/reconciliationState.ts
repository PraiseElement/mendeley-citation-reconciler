import type {
  ApprovedCitationDecision,
  CanonicalReference,
  ExtractedCitationOccurrence,
  OccurrenceReconciliationResult,
  ReconciliationStatus,
} from '@mcr/core';

export type OccurrenceAction = 'approve' | 'skip';

export interface OccurrenceReviewDecision {
  occurrenceId: string;
  action: OccurrenceAction;
  /** Chosen CanonicalReference per itemIndex inside the occurrence */
  selectedRefByItemIndex: Record<number, CanonicalReference>;
  /** Whether the user explicitly confirmed this decision */
  userConfirmed: boolean;
}

export type DecisionMap = Record<string, OccurrenceReviewDecision>;

export function buildInitialDecisionMap(
  results: OccurrenceReconciliationResult[],
): DecisionMap {
  const map: DecisionMap = {};
  for (const res of results) {
    const selectedRefByItemIndex: Record<number, CanonicalReference> = {};
    for (const itemRes of res.itemResults) {
      if (itemRes.topCandidate) {
        selectedRefByItemIndex[itemRes.itemIndex] = itemRes.topCandidate.reference;
      }
    }
    map[res.occurrence.occurrenceId] = {
      occurrenceId: res.occurrence.occurrenceId,
      action: res.overallStatus === 'AUTO_APPROVED' ? 'approve' : 'skip',
      selectedRefByItemIndex,
      userConfirmed: res.overallStatus === 'AUTO_APPROVED',
    };
  }
  return map;
}

export function isOccurrenceFullyResolved(
  res: OccurrenceReconciliationResult,
  decision: OccurrenceReviewDecision | undefined,
): boolean {
  if (!decision || decision.action !== 'approve') return false;
  return res.itemResults.every(
    (item) => Boolean(decision.selectedRefByItemIndex[item.itemIndex]),
  );
}

export function selectCandidateForItem(
  decisions: DecisionMap,
  occurrenceId: string,
  itemIndex: number,
  reference: CanonicalReference,
): DecisionMap {
  const prev = decisions[occurrenceId] ?? {
    occurrenceId,
    action: 'approve' as const,
    selectedRefByItemIndex: {},
    userConfirmed: true,
  };
  return {
    ...decisions,
    [occurrenceId]: {
      ...prev,
      action: 'approve',
      userConfirmed: true,
      selectedRefByItemIndex: {
        ...prev.selectedRefByItemIndex,
        [itemIndex]: reference,
      },
    },
  };
}

export function setOccurrenceAction(
  decisions: DecisionMap,
  occurrenceId: string,
  action: OccurrenceAction,
): DecisionMap {
  const prev = decisions[occurrenceId];
  if (!prev) return decisions;
  return {
    ...decisions,
    [occurrenceId]: {
      ...prev,
      action,
      userConfirmed: true,
    },
  };
}

export interface BatchApproveOutcome {
  decisions: DecisionMap;
  affectedOccurrenceIds: string[];
  affectedParagraphNumbers: number[];
}

/**
 * Apply the selected item references from a source occurrence to all other occurrences
 * sharing the exact same `dedupGroupKey`.
 */
export function batchApproveByDedupGroup(
  results: OccurrenceReconciliationResult[],
  decisions: DecisionMap,
  sourceOccurrenceId: string,
): BatchApproveOutcome {
  const sourceRes = results.find((r) => r.occurrence.occurrenceId === sourceOccurrenceId);
  const sourceDecision = decisions[sourceOccurrenceId];
  if (!sourceRes || !sourceDecision) {
    return { decisions, affectedOccurrenceIds: [], affectedParagraphNumbers: [] };
  }

  const targetKey = sourceRes.occurrence.dedupGroupKey;
  const nextDecisions: DecisionMap = { ...decisions };
  const affectedIds: string[] = [];
  const paragraphSet = new Set<number>();

  for (const res of results) {
    if (res.occurrence.dedupGroupKey !== targetKey) continue;
    const copiedSelection: Record<number, CanonicalReference> = {};
    for (const item of res.itemResults) {
      const picked = sourceDecision.selectedRefByItemIndex[item.itemIndex];
      if (picked) {
        copiedSelection[item.itemIndex] = picked;
      }
    }
    if (res.itemResults.every((item) => Boolean(copiedSelection[item.itemIndex]))) {
      nextDecisions[res.occurrence.occurrenceId] = {
        occurrenceId: res.occurrence.occurrenceId,
        action: 'approve',
        selectedRefByItemIndex: copiedSelection,
        userConfirmed: true,
      };
      affectedIds.push(res.occurrence.occurrenceId);
      paragraphSet.add(res.occurrence.paragraphIndex + 1);
    }
  }

  return {
    decisions: nextDecisions,
    affectedOccurrenceIds: affectedIds,
    affectedParagraphNumbers: Array.from(paragraphSet).sort((a, b) => a - b),
  };
}

export function buildConversionPayload(
  results: OccurrenceReconciliationResult[],
  decisions: DecisionMap,
): {
  approved: ApprovedCitationDecision[];
  skipped: ExtractedCitationOccurrence[];
} {
  const approved: ApprovedCitationDecision[] = [];
  const skipped: ExtractedCitationOccurrence[] = [];

  for (const res of results) {
    const decision = decisions[res.occurrence.occurrenceId];
    if (!decision || decision.action === 'skip') {
      skipped.push(res.occurrence);
      continue;
    }

    const items: ApprovedCitationDecision['items'] = [];
    const confidenceScores: Array<number | null> = [];
    let complete = true;

    for (const itemRes of res.itemResults) {
      const chosen = decision.selectedRefByItemIndex[itemRes.itemIndex];
      if (!chosen) {
        complete = false;
        break;
      }
      const scored = itemRes.candidates.find(
        (c) => c.reference.source_record_key === chosen.source_record_key,
      );
      confidenceScores.push(scored ? scored.score : null);
      items.push({
        reference: chosen,
        locator: itemRes.extractedItem.locator,
        locatorLabel: itemRes.extractedItem.locatorLabel,
        prefix: itemRes.extractedItem.prefix,
        suppressAuthor: res.occurrence.mode === 'suppress-author',
        composite: res.occurrence.mode === 'narrative',
      });
    }

    if (!complete) {
      skipped.push(res.occurrence);
      continue;
    }

    approved.push({
      occurrence: res.occurrence,
      items,
      confidenceScores,
    });
  }

  return { approved, skipped };
}

export function countByStatus(results: OccurrenceReconciliationResult[]): {
  total: number;
  autoApproved: number;
  ambiguous: number;
  unmatched: number;
} {
  const counts = {
    total: results.length,
    autoApproved: 0,
    ambiguous: 0,
    unmatched: 0,
  };
  for (const res of results) {
    const status: ReconciliationStatus = res.overallStatus;
    if (status === 'AUTO_APPROVED') counts.autoApproved += 1;
    else if (status === 'AMBIGUOUS') counts.ambiguous += 1;
    else counts.unmatched += 1;
  }
  return counts;
}
