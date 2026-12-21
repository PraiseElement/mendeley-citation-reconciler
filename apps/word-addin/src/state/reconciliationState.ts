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

/**
 * Preserve explicit user review decisions (manual candidate picks and manual skips)
 * across document rescans or library updates, matching occurrences by position and text.
 */
export function mergeDecisionMapOnRescan(
  prevResults: ReadonlyArray<OccurrenceReconciliationResult>,
  prevDecisions: DecisionMap,
  nextResults: ReadonlyArray<OccurrenceReconciliationResult>,
  activeReferences?: ReadonlyArray<CanonicalReference>,
): DecisionMap {
  const nextMap = buildInitialDecisionMap([...nextResults]);
  if (prevResults.length === 0) {
    return nextMap;
  }

  const refByKey = activeReferences
    ? new Map(activeReferences.map((r) => [r.source_record_key, r]))
    : null;

  const manualEntries: Array<{
    res: OccurrenceReconciliationResult;
    decision: OccurrenceReviewDecision;
  }> = [];

  for (const prevRes of prevResults) {
    const prevDec = prevDecisions[prevRes.occurrence.occurrenceId];
    if (!prevDec || !prevDec.userConfirmed) continue;

    if (prevRes.overallStatus === 'AUTO_APPROVED') {
      const isDefaultAuto =
        prevDec.action === 'approve' &&
        prevRes.itemResults.every(
          (ir) =>
            ir.topCandidate &&
            prevDec.selectedRefByItemIndex[ir.itemIndex]?.source_record_key ===
              ir.topCandidate.reference.source_record_key,
        );
      if (isDefaultAuto) continue;
    }

    manualEntries.push({ res: prevRes, decision: prevDec });
  }

  if (manualEntries.length === 0) {
    return nextMap;
  }

  const claimedNextIndices = new Set<number>();
  const matchedNextByManualIdx = new Map<number, number>();

  // Pass 1: exact paragraphIndex + startOffset + rawText + item count
  manualEntries.forEach(({ res }, mIdx) => {
    const oldOcc = res.occurrence;
    for (let nIdx = 0; nIdx < nextResults.length; nIdx += 1) {
      if (claimedNextIndices.has(nIdx)) continue;
      const nextOcc = nextResults[nIdx]!.occurrence;
      if (
        nextOcc.paragraphIndex === oldOcc.paragraphIndex &&
        nextOcc.startOffset === oldOcc.startOffset &&
        nextOcc.rawText === oldOcc.rawText &&
        nextOcc.items.length === oldOcc.items.length
      ) {
        claimedNextIndices.add(nIdx);
        matchedNextByManualIdx.set(mIdx, nIdx);
        break;
      }
    }
  });

  // Pass 2: same paragraphIndex + rawText + item count
  manualEntries.forEach(({ res }, mIdx) => {
    if (matchedNextByManualIdx.has(mIdx)) return;
    const oldOcc = res.occurrence;
    let bestNIdx = -1;
    let bestDist = Number.POSITIVE_INFINITY;
    for (let nIdx = 0; nIdx < nextResults.length; nIdx += 1) {
      if (claimedNextIndices.has(nIdx)) continue;
      const nextOcc = nextResults[nIdx]!.occurrence;
      if (
        nextOcc.paragraphIndex === oldOcc.paragraphIndex &&
        nextOcc.rawText === oldOcc.rawText &&
        nextOcc.items.length === oldOcc.items.length
      ) {
        const dist = Math.abs(nextOcc.startOffset - oldOcc.startOffset);
        if (dist < bestDist) {
          bestDist = dist;
          bestNIdx = nIdx;
        }
      }
    }
    if (bestNIdx >= 0) {
      claimedNextIndices.add(bestNIdx);
      matchedNextByManualIdx.set(mIdx, bestNIdx);
    }
  });

  // Pass 3: shifted paragraphIndex + matching rawText or dedupGroupKey/mode
  manualEntries.forEach(({ res }, mIdx) => {
    if (matchedNextByManualIdx.has(mIdx)) return;
    const oldOcc = res.occurrence;
    let bestNIdx = -1;
    let bestCost = Number.POSITIVE_INFINITY;
    for (let nIdx = 0; nIdx < nextResults.length; nIdx += 1) {
      if (claimedNextIndices.has(nIdx)) continue;
      const nextOcc = nextResults[nIdx]!.occurrence;
      if (nextOcc.items.length !== oldOcc.items.length) continue;
      const exactText = nextOcc.rawText === oldOcc.rawText;
      const sameSig =
        nextOcc.dedupGroupKey === oldOcc.dedupGroupKey && nextOcc.mode === oldOcc.mode;
      if (!exactText && !sameSig) continue;

      const cost =
        (exactText ? 0 : 500000) +
        Math.abs(nextOcc.paragraphIndex - oldOcc.paragraphIndex) * 10000 +
        Math.abs(nextOcc.startOffset - oldOcc.startOffset);
      if (cost < bestCost) {
        bestCost = cost;
        bestNIdx = nIdx;
      }
    }
    if (bestNIdx >= 0) {
      claimedNextIndices.add(bestNIdx);
      matchedNextByManualIdx.set(mIdx, bestNIdx);
    }
  });

  manualEntries.forEach(({ decision }, mIdx) => {
    const nIdx = matchedNextByManualIdx.get(mIdx);
    if (nIdx === undefined) return;
    const nextRes = nextResults[nIdx]!;
    const fallback = nextMap[nextRes.occurrence.occurrenceId];
    const mergedSelection: Record<number, CanonicalReference> = {
      ...(fallback?.selectedRefByItemIndex ?? {}),
    };

    let allApprovedRefsValid = true;
    for (const itemRes of nextRes.itemResults) {
      const prevChosen = decision.selectedRefByItemIndex[itemRes.itemIndex];
      if (!prevChosen) {
        allApprovedRefsValid = false;
        continue;
      }
      if (refByKey) {
        const liveRef = refByKey.get(prevChosen.source_record_key);
        if (!liveRef) {
          allApprovedRefsValid = false;
          continue;
        }
        mergedSelection[itemRes.itemIndex] = liveRef;
      } else {
        mergedSelection[itemRes.itemIndex] = prevChosen;
      }
    }

    if (decision.action === 'approve' && !allApprovedRefsValid) {
      return;
    }

    nextMap[nextRes.occurrence.occurrenceId] = {
      occurrenceId: nextRes.occurrence.occurrenceId,
      action: decision.action,
      selectedRefByItemIndex: mergedSelection,
      userConfirmed: true,
    };
  });

  return nextMap;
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
