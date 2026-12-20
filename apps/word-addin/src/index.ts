export { WordAddinApp, type TaskPaneTab, type WordAddinAppProps } from './App.js';
export {
  createDefaultPreviewDocx,
  InMemoryPreviewWordBridge,
  OfficeJsWordBridge,
  segmentsToHtml,
  type ConvertCitationsParams,
  type LocateResult,
  type WordHostAdapter,
} from './office/wordBridge.js';
export {
  batchApproveByDedupGroup,
  buildConversionPayload,
  buildInitialDecisionMap,
  countByStatus,
  isOccurrenceFullyResolved,
  selectCandidateForItem,
  setOccurrenceAction,
  type BatchApproveOutcome,
  type DecisionMap,
  type OccurrenceAction,
  type OccurrenceReviewDecision,
} from './state/reconciliationState.js';
export const MCR_WORD_ADDIN_APP_ID = 'mcr-word-addin';
