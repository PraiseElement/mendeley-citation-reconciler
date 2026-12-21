import citeproc, { type CiteprocCitationCluster, type CiteprocEngine } from 'citeproc';
import type { CslItemData } from '../schema/index.js';
import { getCslLocaleXml } from './locales.js';
import { parseCiteprocHtmlToSegments, segmentsToPlainText, type RichTextSegment } from './rich-text.js';
import { getCslStyleDescriptor, getCslStyleXml } from './styles.js';

export interface FormatClusterInput {
  citationId: string;
  mode: 'parenthetical' | 'narrative' | 'suppress-author' | 'embedded-parenthetical';
  /** Optional author text used when formatting composite citations under numeric styles */
  narrativeAuthorPrefix?: string;
  items: Array<{
    csl: CslItemData;
    locator?: string;
    locatorLabel?: string;
    prefix?: string;
    suffix?: string;
    suppressAuthor?: boolean;
    composite?: boolean;
  }>;
}

export interface FormattedClusterOutput {
  citationId: string;
  /** Raw HTML/text string returned by citeproc-js (stored in Mendeley manualOverride.citeprocText) */
  rawCiteprocText: string;
  /** Parsed rich-text runs for Word OOXML insertion */
  segments: RichTextSegment[];
  /** Plain visible text flattened from `segments` */
  plainText: string;
}

export interface FormattedDocumentResult {
  styleId: string;
  styleDescriptor: ReturnType<typeof getCslStyleDescriptor>;
  locale: string;
  clusters: Map<string, FormattedClusterOutput>;
  bibliographyEntries: RichTextSegment[][];
  bibliographyPlainTexts: string[];
}

function getCiteprocEngineCtor(): typeof citeproc.Engine {
  const mod = citeproc as unknown as {
    Engine?: typeof citeproc.Engine;
    default?: { Engine?: typeof citeproc.Engine };
  };
  const ctor = mod.Engine ?? mod.default?.Engine;
  if (!ctor) {
    throw new Error('Failed to load citeproc CSL.Engine constructor.');
  }
  return ctor;
}

function stripBalancedOuterParentheses(segments: RichTextSegment[]): RichTextSegment[] {
  const plain = segmentsToPlainText(segments);
  if (plain.length < 2 || !plain.startsWith('(') || !plain.endsWith(')')) {
    return segments;
  }
  let depth = 0;
  for (let i = 0; i < plain.length; i += 1) {
    if (plain[i] === '(') depth += 1;
    else if (plain[i] === ')') depth -= 1;
    if (depth === 0 && i < plain.length - 1) {
      return segments;
    }
  }
  if (depth !== 0) return segments;

  const cloned = segments.map((s) => ({ ...s }));
  for (let i = 0; i < cloned.length; i += 1) {
    const seg = cloned[i]!;
    if (seg.text.length > 0) {
      if (seg.text.startsWith('(')) {
        seg.text = seg.text.slice(1);
      }
      break;
    }
  }
  for (let i = cloned.length - 1; i >= 0; i -= 1) {
    const seg = cloned[i]!;
    if (seg.text.length > 0) {
      if (seg.text.endsWith(')')) {
        seg.text = seg.text.slice(0, -1);
      }
      break;
    }
  }
  return cloned.filter((s) => s.text.length > 0);
}

/**
 * Format all citation clusters and the combined document bibliography using `citeproc-js`
 * entirely offline with bundled CSL 1.0.2 locales and styles.
 */
export function formatDocumentCitationsAndBibliography(params: {
  styleId: string;
  locale?: string;
  clusters: FormatClusterInput[];
  /** Optional extra uncited items to include in the bibliography */
  uncitedItems?: CslItemData[];
}): FormattedDocumentResult {
  const styleDescriptor = getCslStyleDescriptor(params.styleId);
  const styleXml = getCslStyleXml(params.styleId);
  const locale = params.locale ?? styleDescriptor.defaultLocale ?? 'en-US';

  const itemsById = new Map<string, CslItemData>();
  for (const cluster of params.clusters) {
    for (const item of cluster.items) {
      if (item.csl.id && !itemsById.has(item.csl.id)) {
        itemsById.set(item.csl.id, item.csl);
      }
    }
  }
  for (const extra of params.uncitedItems ?? []) {
    if (extra.id && !itemsById.has(extra.id)) {
      itemsById.set(extra.id, extra);
    }
  }

  const EngineCtor = getCiteprocEngineCtor();
  const engine: CiteprocEngine = new EngineCtor(
    {
      retrieveLocale: (lang: string) => getCslLocaleXml(lang),
      retrieveItem: (id: string) => {
        const found = itemsById.get(id);
        if (!found) {
          throw new Error(`citeproc retrieveItem: unknown CSL item id "${id}".`);
        }
        return found as unknown as Record<string, unknown>;
      },
    },
    styleXml,
    locale,
    true,
  );

  const clusterById = new Map<string, FormatClusterInput>();
  const citeprocClusters: CiteprocCitationCluster[] = params.clusters.map((cluster) => {
    clusterById.set(cluster.citationId, cluster);
    const isComposite =
      cluster.mode === 'narrative' || cluster.items.some((i) => Boolean(i.composite));
    return {
      citationID: cluster.citationId,
      properties: {
        noteIndex: 0,
        ...(isComposite ? { mode: 'composite' } : {}),
      },
      citationItems: cluster.items.map((item) => ({
        id: item.csl.id,
        ...(item.locator ? { locator: item.locator } : {}),
        ...(item.locatorLabel ? { label: item.locatorLabel } : {}),
        ...(item.prefix ? { prefix: item.prefix } : {}),
        ...(item.suffix ? { suffix: item.suffix } : {}),
        ...(cluster.mode === 'suppress-author' || item.suppressAuthor
          ? { 'suppress-author': true }
          : {}),
        ...(isComposite ? { composite: true } : {}),
      })),
    };
  });

  const formattedClusters = new Map<string, FormattedClusterOutput>();
  if (citeprocClusters.length > 0) {
    const rebuilt = engine.rebuildProcessorState(citeprocClusters, 'html');
    for (const [citationId, _noteIdx, rawHtml] of rebuilt) {
      const input = clusterById.get(citationId);
      let displayHtml = rawHtml;
      if (displayHtml.includes('[NO_PRINTED_FORM]')) {
        const stripped = displayHtml.replace(/\[NO_PRINTED_FORM\]\s*/g, '').trim();
        displayHtml = input?.narrativeAuthorPrefix
          ? stripped
            ? `${input.narrativeAuthorPrefix} ${stripped}`
            : input.narrativeAuthorPrefix
          : stripped;
      }
      let segments = parseCiteprocHtmlToSegments(displayHtml);
      if (input?.mode === 'embedded-parenthetical') {
        segments = stripBalancedOuterParentheses(segments);
      }
      formattedClusters.set(citationId, {
        citationId,
        rawCiteprocText: rawHtml,
        segments,
        plainText: segmentsToPlainText(segments),
      });
    }
  } else if (params.uncitedItems && params.uncitedItems.length > 0) {
    engine.updateItems(params.uncitedItems.map((i) => i.id));
  }

  const bibResult = itemsById.size > 0 ? engine.makeBibliography() : false;
  const bibliographyEntries: RichTextSegment[][] = [];
  const bibliographyPlainTexts: string[] = [];

  if (bibResult !== false && Array.isArray(bibResult[1])) {
    for (const entryHtml of bibResult[1]) {
      const segments = parseCiteprocHtmlToSegments(entryHtml.trim());
      if (segments.length > 0) {
        bibliographyEntries.push(segments);
        bibliographyPlainTexts.push(segmentsToPlainText(segments));
      }
    }
  }

  return {
    styleId: params.styleId,
    styleDescriptor,
    locale,
    clusters: formattedClusters,
    bibliographyEntries,
    bibliographyPlainTexts,
  };
}
