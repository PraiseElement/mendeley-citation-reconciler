import type { CitationAdapterMode } from '../adapters/index.js';
import type { PreservationCheckReport } from './preservation-check.js';

export interface ReconciliationAuditEntry {
  occurrenceId: string;
  paragraphIndex: number;
  rawText: string;
  mode: string;
  action: 'converted' | 'skipped';
  adapterMode: CitationAdapterMode;
  managedLabel: string;
  referenceIds: string[];
  mendeleyUuids: Array<string | null>;
  dois: Array<string | null>;
  confidenceScores: Array<number | null>;
  renderedText: string;
}

export interface ReconciliationAuditReport {
  generatedAtIso: string;
  sourceSha256: string;
  outputSha256: string;
  styleId: string;
  adapterMode: CitationAdapterMode;
  managedLabel: string;
  fallbackReason: string | null;
  totalConverted: number;
  totalSkipped: number;
  preservationPassed: boolean;
  preservationDiscrepancies: string[];
  entries: ReconciliationAuditEntry[];
}

export function buildReconciliationAuditReport(params: {
  sourceSha256: string;
  outputSha256: string;
  styleId: string;
  adapterMode: CitationAdapterMode;
  managedLabel: string;
  fallbackReason: string | null;
  entries: ReconciliationAuditEntry[];
  preservation: PreservationCheckReport;
}): ReconciliationAuditReport {
  const totalConverted = params.entries.filter((e) => e.action === 'converted').length;
  const totalSkipped = params.entries.filter((e) => e.action === 'skipped').length;
  return {
    generatedAtIso: new Date().toISOString(),
    sourceSha256: params.sourceSha256,
    outputSha256: params.outputSha256,
    styleId: params.styleId,
    adapterMode: params.adapterMode,
    managedLabel: params.managedLabel,
    fallbackReason: params.fallbackReason,
    totalConverted,
    totalSkipped,
    preservationPassed: params.preservation.passed,
    preservationDiscrepancies: [...params.preservation.discrepancies],
    entries: params.entries,
  };
}

function escapeCsvCell(value: string): string {
  if (/[",\r\n]/.test(value)) {
    return `"${value.replace(/"/g, '""')}"`;
  }
  return value;
}

/**
 * Serialize a ReconciliationAuditReport to RFC 4180 CSV.
 */
export function exportAuditReportCsv(report: ReconciliationAuditReport): string {
  const headers = [
    'occurrence_id',
    'paragraph_index',
    'action',
    'mode',
    'raw_text',
    'rendered_text',
    'adapter_mode',
    'managed_label',
    'reference_ids',
    'mendeley_uuids',
    'dois',
    'confidence_scores',
    'style_id',
    'source_sha256',
    'output_sha256',
    'preservation_passed',
  ];

  const lines = [headers.join(',')];
  for (const entry of report.entries) {
    lines.push(
      [
        entry.occurrenceId,
        String(entry.paragraphIndex),
        entry.action,
        entry.mode,
        entry.rawText,
        entry.renderedText,
        entry.adapterMode,
        entry.managedLabel,
        entry.referenceIds.join('; '),
        entry.mendeleyUuids.map((u) => u ?? '').join('; '),
        entry.dois.map((d) => d ?? '').join('; '),
        entry.confidenceScores.map((s) => (s === null ? '' : String(s))).join('; '),
        report.styleId,
        report.sourceSha256,
        report.outputSha256,
        String(report.preservationPassed),
      ]
        .map(escapeCsvCell)
        .join(','),
    );
  }
  return lines.join('\n');
}

/**
 * Serialize a ReconciliationAuditReport to formatted JSON.
 */
export function exportAuditReportJson(report: ReconciliationAuditReport): string {
  return JSON.stringify(report, null, 2);
}
