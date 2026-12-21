import type {
  ApprovedCitationDecision,
  CanonicalReference,
  ExtractedCitationOccurrence,
  OccurrenceReconciliationResult,
} from '@mcr/core';

export type WebDecisionAction = 'approve' | 'skip';

export interface WebOccurrenceDecision {
  occurrenceId: string;
  action: WebDecisionAction;
  selectedRefByItemIndex: Record<number, CanonicalReference>;
  userConfirmed: boolean;
}

export type WebDecisionMap = Record<string, WebOccurrenceDecision>;

export function buildInitialWebDecisions(
  results: OccurrenceReconciliationResult[],
): WebDecisionMap {
  const map: WebDecisionMap = {};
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

export function mergeWebDecisionsOnRescan(
  prevResults: ReadonlyArray<OccurrenceReconciliationResult>,
  prevDecisions: WebDecisionMap,
  nextResults: ReadonlyArray<OccurrenceReconciliationResult>,
  activeReferences?: ReadonlyArray<CanonicalReference>,
): WebDecisionMap {
  const nextMap = buildInitialWebDecisions([...nextResults]);
  if (prevResults.length === 0) {
    return nextMap;
  }

  const refByKey = activeReferences
    ? new Map(activeReferences.map((r) => [r.source_record_key, r]))
    : null;

  const manualEntries: Array<{
    res: OccurrenceReconciliationResult;
    decision: WebOccurrenceDecision;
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

export function isWebOccurrenceResolved(
  res: OccurrenceReconciliationResult,
  decision: WebOccurrenceDecision | undefined,
): boolean {
  if (!decision || decision.action !== 'approve') return false;
  return res.itemResults.every((item) => Boolean(decision.selectedRefByItemIndex[item.itemIndex]));
}

export function selectWebCandidate(
  decisions: WebDecisionMap,
  occurrenceId: string,
  itemIndex: number,
  reference: CanonicalReference,
): WebDecisionMap {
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

export function setWebOccurrenceAction(
  decisions: WebDecisionMap,
  occurrenceId: string,
  action: WebDecisionAction,
): WebDecisionMap {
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

export interface WebBatchApproveOutcome {
  decisions: WebDecisionMap;
  affectedOccurrenceIds: string[];
  affectedParagraphNumbers: number[];
}

export function batchApproveWebDedupGroup(
  results: OccurrenceReconciliationResult[],
  decisions: WebDecisionMap,
  sourceOccurrenceId: string,
): WebBatchApproveOutcome {
  const sourceRes = results.find((r) => r.occurrence.occurrenceId === sourceOccurrenceId);
  const sourceDecision = decisions[sourceOccurrenceId];
  if (!sourceRes || !sourceDecision) {
    return { decisions, affectedOccurrenceIds: [], affectedParagraphNumbers: [] };
  }

  const targetKey = sourceRes.occurrence.dedupGroupKey;
  const nextDecisions: WebDecisionMap = { ...decisions };
  const affectedOccurrenceIds: string[] = [];
  const paragraphNums = new Set<number>();

  for (const res of results) {
    if (res.occurrence.dedupGroupKey !== targetKey) continue;
    const copied: Record<number, CanonicalReference> = {};
    for (const item of res.itemResults) {
      const picked = sourceDecision.selectedRefByItemIndex[item.itemIndex];
      if (picked) {
        copied[item.itemIndex] = picked;
      }
    }
    if (res.itemResults.every((item) => Boolean(copied[item.itemIndex]))) {
      nextDecisions[res.occurrence.occurrenceId] = {
        occurrenceId: res.occurrence.occurrenceId,
        action: 'approve',
        selectedRefByItemIndex: copied,
        userConfirmed: true,
      };
      affectedOccurrenceIds.push(res.occurrence.occurrenceId);
      paragraphNums.add(res.occurrence.paragraphIndex + 1);
    }
  }

  return {
    decisions: nextDecisions,
    affectedOccurrenceIds,
    affectedParagraphNumbers: Array.from(paragraphNums).sort((a, b) => a - b),
  };
}

export function buildWebConversionPayload(
  results: OccurrenceReconciliationResult[],
  decisions: WebDecisionMap,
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

export function summarizeWebCounts(
  results: OccurrenceReconciliationResult[],
  decisions: WebDecisionMap,
): {
  total: number;
  autoApproved: number;
  ambiguous: number;
  unmatched: number;
  approvedForExport: number;
} {
  let autoApproved = 0;
  let ambiguous = 0;
  let unmatched = 0;
  let approvedForExport = 0;

  for (const res of results) {
    if (res.overallStatus === 'AUTO_APPROVED') autoApproved += 1;
    else if (res.overallStatus === 'AMBIGUOUS') ambiguous += 1;
    else unmatched += 1;

    if (isWebOccurrenceResolved(res, decisions[res.occurrence.occurrenceId])) {
      approvedForExport += 1;
    }
  }

  return {
    total: results.length,
    autoApproved,
    ambiguous,
    unmatched,
    approvedForExport,
  };
}
