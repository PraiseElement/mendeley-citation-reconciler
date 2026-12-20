export interface RichTextSegment {
  text: string;
  italic?: boolean;
  bold?: boolean;
  superscript?: boolean;
}

function decodeHtmlEntities(raw: string): string {
  return raw
    .replace(/&#(\d+);/g, (_, dec: string) => String.fromCodePoint(Number.parseInt(dec, 10)))
    .replace(/&#x([0-9a-f]+);/gi, (_, hex: string) => String.fromCodePoint(Number.parseInt(hex, 16)))
    .replace(/&nbsp;/gi, '\u00A0')
    .replace(/&amp;/gi, '&')
    .replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>')
    .replace(/&quot;/gi, '"')
    .replace(/&apos;/gi, "'");
}

function pushMergedSegment(segments: RichTextSegment[], next: RichTextSegment): void {
  if (!next.text) return;
  const prev = segments[segments.length - 1];
  if (
    prev &&
    Boolean(prev.italic) === Boolean(next.italic) &&
    Boolean(prev.bold) === Boolean(next.bold) &&
    Boolean(prev.superscript) === Boolean(next.superscript)
  ) {
    prev.text += next.text;
    return;
  }
  const clean: RichTextSegment = { text: next.text };
  if (next.italic) clean.italic = true;
  if (next.bold) clean.bold = true;
  if (next.superscript) clean.superscript = true;
  segments.push(clean);
}

/**
 * Parse `citeproc-js` HTML output (`<i>`, `<em>`, `<b>`, `<strong>`, `<sup>`,
 * `div.csl-left-margin`, `div.csl-right-inline`) into structured RichTextSegment runs
 * suitable for Word OOXML (`<w:r>`) creation.
 */
export function parseCiteprocHtmlToSegments(html: string): RichTextSegment[] {
  const segments: RichTextSegment[] = [];
  let italicDepth = 0;
  let boldDepth = 0;
  let supDepth = 0;
  let inLeftMargin = false;

  const tokenRegex = /<\/?([a-zA-Z0-9]+)(?:\s+[^>]*)?\/?>|[^<]+/g;
  for (const match of html.matchAll(tokenRegex)) {
    const token = match[0];
    if (!token.startsWith('<')) {
      const decoded = decodeHtmlEntities(token);
      pushMergedSegment(segments, {
        text: decoded,
        italic: italicDepth > 0,
        bold: boldDepth > 0,
        superscript: supDepth > 0,
      });
      continue;
    }

    const isClose = token.startsWith('</');
    const isSelfClose = token.endsWith('/>');
    const tagName = (match[1] ?? '').toLowerCase();

    if (tagName === 'i' || tagName === 'em') {
      if (isClose) italicDepth = Math.max(0, italicDepth - 1);
      else if (!isSelfClose) italicDepth += 1;
    } else if (tagName === 'b' || tagName === 'strong') {
      if (isClose) boldDepth = Math.max(0, boldDepth - 1);
      else if (!isSelfClose) boldDepth += 1;
    } else if (tagName === 'sup') {
      if (isClose) supDepth = Math.max(0, supDepth - 1);
      else if (!isSelfClose) supDepth += 1;
    } else if (tagName === 'div') {
      if (!isClose && !isSelfClose && /class=["'][^"']*csl-left-margin[^"']*["']/i.test(token)) {
        inLeftMargin = true;
      } else if (isClose && inLeftMargin) {
        inLeftMargin = false;
        pushMergedSegment(segments, { text: '\t' });
      }
    } else if (tagName === 'br') {
      pushMergedSegment(segments, { text: '\n' });
    }
  }

  // Collapse accidental leading/trailing tab noise on plain single-block entries
  return segments;
}

/**
 * Flatten rich-text segments into plain visible text.
 */
export function segmentsToPlainText(segments: RichTextSegment[]): string {
  return segments.map((s) => s.text).join('');
}
