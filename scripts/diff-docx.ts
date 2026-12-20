import { mkdir, readFile, writeFile } from 'node:fs/promises';
import { dirname, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import JSZip from 'jszip';
import { inspectDocxBuffer, type DocxInspectionReport } from './inspect-mendeley.js';
import { decodeZipText, formatXml, isXmlPath, sha256Hex } from './xml-utils.js';

export interface ChangedXmlPartDiff {
  path: string;
  status: 'added' | 'removed' | 'modified';
  beforeEncoding?: string;
  afterEncoding?: string;
  unifiedDiff: string;
}

export interface ChangedBinaryPart {
  path: string;
  status: 'added' | 'removed' | 'modified';
  beforeSize?: number;
  afterSize?: number;
  beforeSha256?: string;
  afterSha256?: string;
}

export interface SdtChangeSummary {
  key: string;
  status: 'added' | 'removed' | 'modified';
  beforeText?: string;
  afterText?: string;
  beforeTag?: string;
  afterTag?: string;
}

export interface DocxDiffReport {
  beforeLabel: string;
  afterLabel: string;
  beforeSha256: string;
  afterSha256: string;
  addedParts: string[];
  removedParts: string[];
  modifiedParts: string[];
  unchangedParts: string[];
  sdtChanges: SdtChangeSummary[];
  beforeUuids: string[];
  afterUuids: string[];
  xmlDiffs: ChangedXmlPartDiff[];
  binaryChanges: ChangedBinaryPart[];
}

type DiffOp =
  | { type: 'equal'; line: string }
  | { type: 'delete'; line: string }
  | { type: 'insert'; line: string };

/**
 * Compute line-by-line unified diff hunks with common prefix/suffix trimming
 * and context lines around edits.
 */
function createUnifiedDiff(
  beforeText: string,
  afterText: string,
  pathLabel: string,
  contextLines = 3,
): string {
  const aLines = beforeText === '' ? [] : beforeText.split('\n');
  const bLines = afterText === '' ? [] : afterText.split('\n');

  // Trim identical prefix & suffix to keep DP matrix minimal
  let prefix = 0;
  while (
    prefix < aLines.length &&
    prefix < bLines.length &&
    aLines[prefix] === bLines[prefix]
  ) {
    prefix += 1;
  }

  let suffix = 0;
  while (
    suffix < aLines.length - prefix &&
    suffix < bLines.length - prefix &&
    aLines[aLines.length - 1 - suffix] === bLines[bLines.length - 1 - suffix]
  ) {
    suffix += 1;
  }

  const aMid = aLines.slice(prefix, aLines.length - suffix);
  const bMid = bLines.slice(prefix, bLines.length - suffix);

  const ops: DiffOp[] = [];
  for (let i = 0; i < prefix; i += 1) {
    ops.push({ type: 'equal', line: aLines[i]! });
  }

  if (aMid.length * bMid.length <= 2_000_000) {
    // Standard LCS DP over the trimmed middle slice
    const n = aMid.length;
    const m = bMid.length;
    const dp = new Int32Array((n + 1) * (m + 1));
    const stride = m + 1;

    for (let i = n - 1; i >= 0; i -= 1) {
      for (let j = m - 1; j >= 0; j -= 1) {
        if (aMid[i] === bMid[j]) {
          dp[i * stride + j] = dp[(i + 1) * stride + (j + 1)]! + 1;
        } else {
          const down = dp[(i + 1) * stride + j]!;
          const right = dp[i * stride + (j + 1)]!;
          dp[i * stride + j] = down >= right ? down : right;
        }
      }
    }

    let i = 0;
    let j = 0;
    while (i < n && j < m) {
      if (aMid[i] === bMid[j]) {
        ops.push({ type: 'equal', line: aMid[i]! });
        i += 1;
        j += 1;
      } else if (dp[(i + 1) * stride + j]! >= dp[i * stride + (j + 1)]!) {
        ops.push({ type: 'delete', line: aMid[i]! });
        i += 1;
      } else {
        ops.push({ type: 'insert', line: bMid[j]! });
        j += 1;
      }
    }
    while (i < n) {
      ops.push({ type: 'delete', line: aMid[i]! });
      i += 1;
    }
    while (j < m) {
      ops.push({ type: 'insert', line: bMid[j]! });
      j += 1;
    }
  } else {
    // Fallback for huge XML diffs to avoid excessive memory usage
    for (const line of aMid) ops.push({ type: 'delete', line });
    for (const line of bMid) ops.push({ type: 'insert', line });
  }

  for (let i = aLines.length - suffix; i < aLines.length; i += 1) {
    ops.push({ type: 'equal', line: aLines[i]! });
  }

  // Group non-equal ops into unified diff hunks
  const changeIndices: number[] = [];
  ops.forEach((op, idx) => {
    if (op.type !== 'equal') changeIndices.push(idx);
  });

  if (changeIndices.length === 0) {
    return '(Formatting/encoding changed, normalized XML lines identical)';
  }

  const hunks: Array<{ start: number; end: number }> = [];
  for (const idx of changeIndices) {
    const start = Math.max(0, idx - contextLines);
    const end = Math.min(ops.length - 1, idx + contextLines);
    const prev = hunks[hunks.length - 1];
    if (prev && start <= prev.end + 1) {
      prev.end = end;
    } else {
      hunks.push({ start, end });
    }
  }

  // Compute 1-based line numbers before each op
  const aLineAtOp = new Array<number>(ops.length);
  const bLineAtOp = new Array<number>(ops.length);
  let aCur = 1;
  let bCur = 1;
  for (let idx = 0; idx < ops.length; idx += 1) {
    aLineAtOp[idx] = aCur;
    bLineAtOp[idx] = bCur;
    const op = ops[idx]!;
    if (op.type === 'equal') {
      aCur += 1;
      bCur += 1;
    } else if (op.type === 'delete') {
      aCur += 1;
    } else {
      bCur += 1;
    }
  }

  const out: string[] = [`--- a/${pathLabel}`, `+++ b/${pathLabel}`];
  for (const hunk of hunks) {
    const aStart = aLineAtOp[hunk.start] ?? 1;
    const bStart = bLineAtOp[hunk.start] ?? 1;
    let aCount = 0;
    let bCount = 0;
    const body: string[] = [];

    for (let idx = hunk.start; idx <= hunk.end; idx += 1) {
      const op = ops[idx]!;
      if (op.type === 'equal') {
        aCount += 1;
        bCount += 1;
        body.push(` ${op.line}`);
      } else if (op.type === 'delete') {
        aCount += 1;
        body.push(`-${op.line}`);
      } else {
        bCount += 1;
        body.push(`+${op.line}`);
      }
    }

    out.push(`@@ -${aStart},${aCount} +${bStart},${bCount} @@`);
    out.push(...body);
  }

  return out.join('\n');
}

function collectAllUuids(report: DocxInspectionReport): string[] {
  const set = new Set<string>();
  for (const sdt of report.sdts) {
    for (const u of sdt.payloads.uuids) set.add(u);
  }
  for (const field of report.fields) {
    for (const u of field.payloads.uuids) set.add(u);
  }
  for (const custom of report.customXmlParts) {
    for (const u of custom.payloads.uuids) set.add(u);
  }
  return Array.from(set).sort();
}

function summarizeSdtChanges(
  before: DocxInspectionReport,
  after: DocxInspectionReport,
): SdtChangeSummary[] {
  const keyOf = (s: DocxInspectionReport['sdts'][number], fallbackIdx: number) =>
    `${s.part}#${s.id ?? `idx-${fallbackIdx}`}`;

  const beforeMap = new Map(before.sdts.map((s, i) => [keyOf(s, i), s]));
  const afterMap = new Map(after.sdts.map((s, i) => [keyOf(s, i), s]));
  const allKeys = Array.from(new Set([...beforeMap.keys(), ...afterMap.keys()]));

  const changes: SdtChangeSummary[] = [];
  for (const key of allKeys) {
    const b = beforeMap.get(key);
    const a = afterMap.get(key);
    if (!b && a) {
      changes.push({
        key,
        status: 'added',
        afterText: a.innerText,
        afterTag: a.tag,
      });
    } else if (b && !a) {
      changes.push({
        key,
        status: 'removed',
        beforeText: b.innerText,
        beforeTag: b.tag,
      });
    } else if (b && a) {
      if (b.innerText !== a.innerText || b.tag !== a.tag || b.alias !== a.alias) {
        changes.push({
          key,
          status: 'modified',
          beforeText: b.innerText,
          afterText: a.innerText,
          beforeTag: b.tag,
          afterTag: a.tag,
        });
      }
    }
  }
  return changes;
}

/**
 * Diff two .docx buffers and return only the changed parts, semantic citation changes,
 * and unified XML diffs.
 */
export async function diffDocxBuffers(
  beforeBuf: Uint8Array,
  afterBuf: Uint8Array,
  beforeLabel = 'before.docx',
  afterLabel = 'after.docx',
): Promise<DocxDiffReport> {
  const [beforeZip, afterZip, beforeReport, afterReport] = await Promise.all([
    JSZip.loadAsync(beforeBuf),
    JSZip.loadAsync(afterBuf),
    inspectDocxBuffer(beforeBuf, beforeLabel),
    inspectDocxBuffer(afterBuf, afterLabel),
  ]);

  const beforePaths = new Set(
    Object.keys(beforeZip.files).filter((p) => !beforeZip.files[p]?.dir),
  );
  const afterPaths = new Set(
    Object.keys(afterZip.files).filter((p) => !afterZip.files[p]?.dir),
  );
  const allPaths = Array.from(new Set([...beforePaths, ...afterPaths])).sort((a, b) =>
    a.localeCompare(b),
  );

  const addedParts: string[] = [];
  const removedParts: string[] = [];
  const modifiedParts: string[] = [];
  const unchangedParts: string[] = [];
  const xmlDiffs: ChangedXmlPartDiff[] = [];
  const binaryChanges: ChangedBinaryPart[] = [];

  for (const path of allPaths) {
    const bEntry = beforeZip.files[path];
    const aEntry = afterZip.files[path];

    if (!bEntry && aEntry) {
      addedParts.push(path);
      const aBytes = await aEntry.async('uint8array');
      if (isXmlPath(path)) {
        const decoded = decodeZipText(aBytes);
        const formatted = formatXml(decoded.text);
        xmlDiffs.push({
          path,
          status: 'added',
          afterEncoding: decoded.encoding,
          unifiedDiff: createUnifiedDiff('', formatted, path),
        });
      } else {
        binaryChanges.push({
          path,
          status: 'added',
          afterSize: aBytes.byteLength,
          afterSha256: sha256Hex(aBytes),
        });
      }
      continue;
    }

    if (bEntry && !aEntry) {
      removedParts.push(path);
      const bBytes = await bEntry.async('uint8array');
      if (isXmlPath(path)) {
        const decoded = decodeZipText(bBytes);
        const formatted = formatXml(decoded.text);
        xmlDiffs.push({
          path,
          status: 'removed',
          beforeEncoding: decoded.encoding,
          unifiedDiff: createUnifiedDiff(formatted, '', path),
        });
      } else {
        binaryChanges.push({
          path,
          status: 'removed',
          beforeSize: bBytes.byteLength,
          beforeSha256: sha256Hex(bBytes),
        });
      }
      continue;
    }

    if (bEntry && aEntry) {
      const [bBytes, aBytes] = await Promise.all([
        bEntry.async('uint8array'),
        aEntry.async('uint8array'),
      ]);
      const bHash = sha256Hex(bBytes);
      const aHash = sha256Hex(aBytes);

      if (bHash === aHash) {
        unchangedParts.push(path);
        continue;
      }

      if (isXmlPath(path)) {
        const bDecoded = decodeZipText(bBytes);
        const aDecoded = decodeZipText(aBytes);
        const bFormatted = formatXml(bDecoded.text);
        const aFormatted = formatXml(aDecoded.text);

        if (bFormatted === aFormatted && bDecoded.encoding === aDecoded.encoding) {
          unchangedParts.push(path);
          continue;
        }

        modifiedParts.push(path);
        xmlDiffs.push({
          path,
          status: 'modified',
          beforeEncoding: bDecoded.encoding,
          afterEncoding: aDecoded.encoding,
          unifiedDiff: createUnifiedDiff(bFormatted, aFormatted, path),
        });
      } else {
        modifiedParts.push(path);
        binaryChanges.push({
          path,
          status: 'modified',
          beforeSize: bBytes.byteLength,
          afterSize: aBytes.byteLength,
          beforeSha256: bHash,
          afterSha256: aHash,
        });
      }
    }
  }

  return {
    beforeLabel,
    afterLabel,
    beforeSha256: sha256Hex(beforeBuf),
    afterSha256: sha256Hex(afterBuf),
    addedParts,
    removedParts,
    modifiedParts,
    unchangedParts,
    sdtChanges: summarizeSdtChanges(beforeReport, afterReport),
    beforeUuids: collectAllUuids(beforeReport),
    afterUuids: collectAllUuids(afterReport),
    xmlDiffs,
    binaryChanges,
  };
}

/**
 * Format a DocxDiffReport into a clean human-readable CLI report.
 */
export function formatDiffReport(report: DocxDiffReport): string {
  const out: string[] = [];
  const hr = '='.repeat(80);
  const subHr = '-'.repeat(80);

  out.push(hr);
  out.push(`MCR MILESTONE 1 — DOCX BEFORE/AFTER XML DIFF REPORT`);
  out.push(hr);
  out.push(`Before   : ${report.beforeLabel} (sha256: ${report.beforeSha256.slice(0, 16)}...)`);
  out.push(`After    : ${report.afterLabel} (sha256: ${report.afterSha256.slice(0, 16)}...)`);
  out.push(`Added    : ${report.addedParts.length} part(s)`);
  out.push(`Removed  : ${report.removedParts.length} part(s)`);
  out.push(`Modified : ${report.modifiedParts.length} part(s)`);
  out.push(`Unchanged: ${report.unchangedParts.length} part(s) [omitted]`);
  out.push('');

  out.push(`1. PACKAGE PART CHANGES`);
  out.push(subHr);
  if (
    report.addedParts.length === 0 &&
    report.removedParts.length === 0 &&
    report.modifiedParts.length === 0
  ) {
    out.push('  (No differences detected between the two .docx packages)');
  } else {
    for (const p of report.addedParts) out.push(`  [+ ADDED]    ${p}`);
    for (const p of report.removedParts) out.push(`  [- REMOVED]  ${p}`);
    for (const p of report.modifiedParts) out.push(`  [~ MODIFIED] ${p}`);
  }
  out.push('');

  out.push(`2. SEMANTIC CITATION SUMMARY (<w:sdt> & UUIDs)`);
  out.push(subHr);
  if (report.sdtChanges.length === 0) {
    out.push('  (No <w:sdt> text/tag changes)');
  } else {
    for (const ch of report.sdtChanges) {
      out.push(`  [${ch.status.toUpperCase()}] ${ch.key}`);
      if (ch.beforeText !== undefined || ch.afterText !== undefined) {
        out.push(
          `    text: ${JSON.stringify(ch.beforeText ?? null)} -> ${JSON.stringify(ch.afterText ?? null)}`,
        );
      }
      if (ch.beforeTag !== ch.afterTag) {
        out.push(
          `    tag : ${JSON.stringify(ch.beforeTag ?? null)} -> ${JSON.stringify(ch.afterTag ?? null)}`,
        );
      }
    }
  }
  out.push(
    `  UUIDs before: ${report.beforeUuids.length > 0 ? report.beforeUuids.join(', ') : '(none)'}`,
  );
  out.push(
    `  UUIDs after : ${report.afterUuids.length > 0 ? report.afterUuids.join(', ') : '(none)'}`,
  );
  out.push('');

  out.push(`3. CHANGED XML PARTS (UNIFIED DIFF)`);
  out.push(subHr);
  if (report.xmlDiffs.length === 0) {
    out.push('  (No XML part differences)');
  } else {
    for (const diff of report.xmlDiffs) {
      const encInfo =
        diff.beforeEncoding || diff.afterEncoding
          ? ` [${diff.beforeEncoding ?? '-'} -> ${diff.afterEncoding ?? '-'}]`
          : '';
      out.push(`*** ${diff.path} (${diff.status.toUpperCase()})${encInfo} ***`);
      out.push(diff.unifiedDiff);
      out.push('');
    }
  }

  if (report.binaryChanges.length > 0) {
    out.push(`4. CHANGED BINARY PARTS`);
    out.push(subHr);
    for (const bin of report.binaryChanges) {
      out.push(
        `  [${bin.status.toUpperCase()}] ${bin.path}: ${bin.beforeSize ?? 0} B -> ${bin.afterSize ?? 0} B`,
      );
    }
    out.push('');
  }

  return out.join('\n');
}

function parseCliArgs(argv: string[]): {
  beforePath?: string;
  afterPath?: string;
  outPath?: string;
} {
  let beforePath: string | undefined;
  let afterPath: string | undefined;
  let outPath: string | undefined;

  for (let i = 0; i < argv.length; i += 1) {
    const arg = argv[i]!;
    if (arg === '--out' && i + 1 < argv.length) {
      outPath = argv[++i];
    } else if (!arg.startsWith('-')) {
      if (!beforePath) beforePath = arg;
      else if (!afterPath) afterPath = arg;
    }
  }

  return { beforePath, afterPath, outPath };
}

async function main(): Promise<void> {
  const { beforePath, afterPath, outPath } = parseCliArgs(process.argv.slice(2));
  if (!beforePath || !afterPath) {
    console.error(
      'Usage: npx tsx scripts/diff-docx.ts <before.docx> <after.docx> [--out <diff-report.txt>]',
    );
    process.exit(1);
  }

  const resolvedBefore = resolve(beforePath);
  const resolvedAfter = resolve(afterPath);

  const [beforeBytes, afterBytes] = await Promise.all([
    readFile(resolvedBefore),
    readFile(resolvedAfter),
  ]);

  const report = await diffDocxBuffers(
    beforeBytes,
    afterBytes,
    resolvedBefore,
    resolvedAfter,
  );
  const formatted = formatDiffReport(report);

  if (outPath) {
    const resolvedOut = resolve(outPath);
    await mkdir(dirname(resolvedOut), { recursive: true });
    await writeFile(resolvedOut, formatted, 'utf8');
    console.log(`Diff report written to ${resolvedOut}`);
  } else {
    console.log(formatted);
  }
}

const isMain =
  Boolean(process.argv[1]) &&
  pathToFileURL(resolve(process.argv[1]!)).href === import.meta.url;

if (isMain) {
  main().catch((err) => {
    console.error(err);
    process.exit(1);
  });
}
