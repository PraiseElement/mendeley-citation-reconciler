export { WebApp, type WebAppProps, type WebAppTab } from './App.js';
export type { WebExportPayload } from './components/WebExportAndStylePanel.js';
export {
  createSampleWebLibrary,
  createSampleWebManuscriptDocx,
  loadWebManuscriptSession,
  readBrowserFileBytes,
  readBrowserFileText,
  type ManuscriptParagraphPreview,
  type WebManuscriptSession,
} from './state/manuscriptSession.js';
export {
  batchApproveWebDedupGroup,
  buildInitialWebDecisions,
  buildWebConversionPayload,
  isWebOccurrenceResolved,
  selectWebCandidate,
  setWebOccurrenceAction,
  summarizeWebCounts,
  type WebBatchApproveOutcome,
  type WebDecisionAction,
  type WebDecisionMap,
  type WebOccurrenceDecision,
} from './state/reviewDecisions.js';
export const WEB_APP = '@mcr/web-app';
