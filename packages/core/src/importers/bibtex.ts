import {
  extractValidUuid,
  normalizeDoi,
  normalizePmid,
  parseAuthorFullName,
  type CanonicalReference,
  type CslDate,
  type CslItemData,
  type CslItemType,
  type CslName,
} from '../schema/index.js';

const BIBTEX_TYPE_MAP: Record<string, CslItemType> = {
  article: 'article-journal',
  book: 'book',
  booklet: 'book',
  manual: 'book',
  inbook: 'chapter',
  incollection: 'chapter',
  inproceedings: 'paper-conference',
  conference: 'paper-conference',
  proceedings: 'book',
  phdthesis: 'thesis',
  mastersthesis: 'thesis',
  techreport: 'report',
  report: 'report',
  unpublished: 'manuscript',
  patent: 'patent',
  dataset: 'dataset',
  software: 'software',
};

const MONTH_MAP: Record<string, number> = {
  jan: 1,
  january: 1,
  feb: 2,
  february: 2,
  mar: 3,
  march: 3,
  apr: 4,
  april: 4,
  may: 5,
  jun: 6,
  june: 6,
  jul: 7,
  july: 7,
  aug: 8,
  august: 8,
  sep: 9,
  sept: 9,
  september: 9,
  oct: 10,
  october: 10,
  nov: 11,
  november: 11,
  dec: 12,
  december: 12,
};

const ACCENT_TABLES: Record<string, Record<string, string>> = {
  "'": {
    a: 'á', e: 'é', i: 'í', o: 'ó', u: 'ú', y: 'ý', c: 'ć', n: 'ń', s: 'ś', z: 'ź',
    A: 'Á', E: 'É', I: 'Í', O: 'Ó', U: 'Ú', Y: 'Ý', C: 'Ć', N: 'Ń', S: 'Ś', Z: 'Ź',
  },
  '`': {
    a: 'à', e: 'è', i: 'ì', o: 'ò', u: 'ù',
    A: 'À', E: 'È', I: 'Ì', O: 'Ò', U: 'Ù',
  },
  '^': {
    a: 'â', e: 'ê', i: 'î', o: 'ô', u: 'û', c: 'ĉ',
    A: 'Â', E: 'Ê', I: 'Î', O: 'Ô', U: 'Û', C: 'Ĉ',
  },
  '"': {
    a: 'ä', e: 'ë', i: 'ï', o: 'ö', u: 'ü', y: 'ÿ',
    A: 'Ä', E: 'Ë', I: 'Ï', O: 'Ö', U: 'Ü', Y: 'Ÿ',
  },
  '~': {
    a: 'ã', n: 'ñ', o: 'õ',
    A: 'Ã', N: 'Ñ', O: 'Õ',
  },
  v: {
    c: 'č', d: 'ď', e: 'ě', n: 'ň', r: 'ř', s: 'š', t: 'ť', z: 'ž',
    C: 'Č', D: 'Ď', E: 'Ě', N: 'Ň', R: 'Ř', S: 'Š', T: 'Ť', Z: 'Ž',
  },
  c: {
    c: 'ç', s: 'ş', t: 'ţ',
    C: 'Ç', S: 'Ş', T: 'Ţ',
  },
  r: {
    a: 'å', u: 'ů',
    A: 'Å', U: 'Ů',
  },
  u: {
    a: 'ă', g: 'ğ',
    A: 'Ă', G: 'Ğ',
  },
  '=': {
    a: 'ā', e: 'ē', i: 'ī', o: 'ō', u: 'ū',
    A: 'Ā', E: 'Ē', I: 'Ī', O: 'Ō', U: 'Ū',
  },
  '.': {
    z: 'ż', c: 'ċ', e: 'ė', g: 'ġ',
    Z: 'Ż', C: 'Ċ', E: 'Ė', G: 'Ġ', I: 'İ',
  },
  H: {
    o: 'ő', u: 'ű',
    O: 'Ő', U: 'Ű',
  },
};

/**
 * Decode common LaTeX diacritics, ligatures, dashes, and protective braces.
 */
export function decodeLatexText(raw: string): string {
  let text = raw;

  // Normalize dotless i/j before accent lookup (e.g., {\'{\i}} -> {\'{i}})
  text = text.replace(/\{\\i\}/g, 'i').replace(/\\i(?![a-zA-Z])/g, 'i');
  text = text.replace(/\{\\j\}/g, 'j').replace(/\\j(?![a-zA-Z])/g, 'j');

  // Symbol accents: {\'{e}}, {\'e}, \'{e}, \"o, \^a, \~n, \`e, \={a}, \.{z}
  // Match outer-braced forms first so closing '}' is never consumed without its matching '{'
  text = text.replace(
    /\{\\(['`"^~=.])(?:\{([A-Za-z])\}|\s*([A-Za-z]))\}/g,
    (full, accent: string, braced?: string, bare?: string) =>
      ACCENT_TABLES[accent]?.[braced ?? bare ?? ''] ?? full,
  );
  text = text.replace(
    /\\(['`"^~=.])\{([A-Za-z])\}/g,
    (full, accent: string, ch: string) => ACCENT_TABLES[accent]?.[ch] ?? full,
  );
  text = text.replace(
    /\\(['`"^~=.])\s*([A-Za-z])/g,
    (full, accent: string, ch: string) => ACCENT_TABLES[accent]?.[ch] ?? full,
  );

  // Letter accents: {\v{Z}}, \v{Z}, \c{c}, \r{a}, \u{g}, \H{o}
  text = text.replace(
    /\{\\([vcrHu])(?:\{([A-Za-z])\}|\s+([A-Za-z]))\}/g,
    (full, accent: string, braced?: string, spaced?: string) =>
      ACCENT_TABLES[accent]?.[braced ?? spaced ?? ''] ?? full,
  );
  text = text.replace(
    /\\([vcrHu])(?:\{([A-Za-z])\}|\s+([A-Za-z]))/g,
    (full, accent: string, braced?: string, spaced?: string) =>
      ACCENT_TABLES[accent]?.[braced ?? spaced ?? ''] ?? full,
  );

  // Special character macros
  const macros: Array<[RegExp, string]> = [
    [/\\aa(?![a-zA-Z])/g, 'å'],
    [/\\AA(?![a-zA-Z])/g, 'Å'],
    [/\\ae(?![a-zA-Z])/g, 'æ'],
    [/\\AE(?![a-zA-Z])/g, 'Æ'],
    [/\\oe(?![a-zA-Z])/g, 'œ'],
    [/\\OE(?![a-zA-Z])/g, 'Œ'],
    [/\\o(?![a-zA-Z])/g, 'ø'],
    [/\\O(?![a-zA-Z])/g, 'Ø'],
    [/\\ss(?![a-zA-Z])/g, 'ß'],
    [/\\l(?![a-zA-Z])/g, 'ł'],
    [/\\L(?![a-zA-Z])/g, 'Ł'],
    [/\\&/g, '&'],
    [/\\%/g, '%'],
    [/\\_/g, '_'],
    [/\\\$/g, '$'],
    [/\\#/g, '#'],
    [/\\textendash(?![a-zA-Z])/g, '–'],
    [/\\textemdash(?![a-zA-Z])/g, '—'],
    [/---/g, '—'],
    [/--/g, '–'],
    [/~/g, ' '],
  ];

  for (const [pattern, replacement] of macros) {
    text = text.replace(pattern, replacement);
  }

  // Strip protective braces iteratively
  let prev = '';
  while (prev !== text) {
    prev = text;
    text = text.replace(/\{([^{}]*)\}/g, '$1');
  }

  return text.replace(/\s+/g, ' ').trim();
}

function splitTopLevelAnd(rawAuthors: string): string[] {
  const parts: string[] = [];
  let depth = 0;
  let start = 0;

  for (let i = 0; i < rawAuthors.length; i += 1) {
    const ch = rawAuthors[i];
    if (ch === '{') {
      depth += 1;
    } else if (ch === '}') {
      depth = Math.max(0, depth - 1);
    } else if (depth === 0) {
      const slice = rawAuthors.slice(i);
      const andMatch = slice.match(/^\s+and\s+/i);
      if (andMatch && i > start) {
        parts.push(rawAuthors.slice(start, i).trim());
        i += andMatch[0].length - 1;
        start = i + 1;
      }
    }
  }

  const tail = rawAuthors.slice(start).trim();
  if (tail) {
    parts.push(tail);
  }
  return parts;
}

function isWrappedInSingleBraceGroup(value: string): boolean {
  const trimmed = value.trim();
  if (!trimmed.startsWith('{') || !trimmed.endsWith('}')) {
    return false;
  }
  let depth = 0;
  for (let i = 0; i < trimmed.length; i += 1) {
    const ch = trimmed[i];
    if (ch === '{') depth += 1;
    else if (ch === '}') {
      depth -= 1;
      if (depth === 0 && i < trimmed.length - 1) {
        return false;
      }
    }
  }
  return depth === 0;
}

function parseBibtexPerson(rawPerson: string): CslName {
  const trimmed = rawPerson.trim();
  if (isWrappedInSingleBraceGroup(trimmed) && !trimmed.includes(',')) {
    // Institutional / literal author wrapped in {...}, e.g. {World Health Organization}
    return { literal: decodeLatexText(trimmed) };
  }
  return parseAuthorFullName(decodeLatexText(trimmed));
}

function parseBibtexDate(yearRaw?: string, monthRaw?: string): CslDate | undefined {
  if (!yearRaw) return undefined;
  const yearMatch = decodeLatexText(yearRaw).match(/\b(1\d{3}|20\d{2}|2100)\b/);
  if (!yearMatch?.[1]) return undefined;

  const parts: number[] = [Number.parseInt(yearMatch[1], 10)];
  if (monthRaw) {
    const cleanMonth = decodeLatexText(monthRaw).toLowerCase();
    const numeric = Number.parseInt(cleanMonth, 10);
    if (Number.isFinite(numeric) && numeric >= 1 && numeric <= 12) {
      parts.push(numeric);
    } else if (MONTH_MAP[cleanMonth]) {
      parts.push(MONTH_MAP[cleanMonth]!);
    }
  }

  return { 'date-parts': [parts] };
}

class BibtexScanner {
  private pos = 0;
  private readonly strings = new Map<string, string>();

  constructor(private readonly input: string) {
    // Pre-populate standard 3-letter BibTeX month macros
    for (const [key, num] of Object.entries(MONTH_MAP)) {
      if (key.length === 3) {
        this.strings.set(key, String(num));
      }
    }
  }

  private skipWsAndComments(): void {
    while (this.pos < this.input.length) {
      const ch = this.input[this.pos]!;
      if (/\s/.test(ch)) {
        this.pos += 1;
      } else if (ch === '%') {
        while (this.pos < this.input.length && this.input[this.pos] !== '\n') {
          this.pos += 1;
        }
      } else {
        break;
      }
    }
  }

  private readIdentifier(): string {
    const start = this.pos;
    while (this.pos < this.input.length && /[^\s=,{}()"@#]/.test(this.input[this.pos]!)) {
      this.pos += 1;
    }
    return this.input.slice(start, this.pos);
  }

  private readBalancedBraces(): string {
    // Assumes current char is '{'
    this.pos += 1;
    const start = this.pos;
    let depth = 1;
    while (this.pos < this.input.length && depth > 0) {
      const ch = this.input[this.pos]!;
      if (ch === '\\') {
        this.pos += 2;
        continue;
      }
      if (ch === '{') depth += 1;
      else if (ch === '}') depth -= 1;
      if (depth > 0) {
        this.pos += 1;
      }
    }
    const content = this.input.slice(start, this.pos);
    if (this.input[this.pos] === '}') {
      this.pos += 1;
    }
    return content;
  }

  private readQuotedValue(): string {
    // Assumes current char is '"'
    this.pos += 1;
    const start = this.pos;
    let depth = 0;
    while (this.pos < this.input.length) {
      const ch = this.input[this.pos]!;
      if (ch === '\\') {
        this.pos += 2;
        continue;
      }
      if (ch === '{') depth += 1;
      else if (ch === '}') depth = Math.max(0, depth - 1);
      else if (ch === '"' && depth === 0) break;
      this.pos += 1;
    }
    const content = this.input.slice(start, this.pos);
    if (this.input[this.pos] === '"') {
      this.pos += 1;
    }
    return content;
  }

  private readValueExpression(closingDelimiter: string): string {
    const chunks: string[] = [];

    while (this.pos < this.input.length) {
      this.skipWsAndComments();
      const ch = this.input[this.pos];
      if (!ch || ch === ',' || ch === closingDelimiter) {
        break;
      }

      if (ch === '{') {
        chunks.push(this.readBalancedBraces());
      } else if (ch === '"') {
        chunks.push(this.readQuotedValue());
      } else {
        const token = this.readIdentifier();
        if (token) {
          const macro = this.strings.get(token.toLowerCase());
          chunks.push(macro !== undefined ? macro : token);
        } else {
          this.pos += 1;
        }
      }

      this.skipWsAndComments();
      if (this.input[this.pos] === '#') {
        this.pos += 1;
        continue;
      }
      break;
    }

    return chunks.join('');
  }

  private skipBalancedBlock(openChar: string, closeChar: string): void {
    this.pos += 1;
    let depth = 1;
    while (this.pos < this.input.length && depth > 0) {
      const ch = this.input[this.pos]!;
      if (ch === '\\') {
        this.pos += 2;
        continue;
      }
      if (ch === openChar) depth += 1;
      else if (ch === closeChar) depth -= 1;
      this.pos += 1;
    }
  }

  scanAll(): Array<{ entryType: string; citeKey: string; fields: Record<string, string> }> {
    const entries: Array<{ entryType: string; citeKey: string; fields: Record<string, string> }> = [];

    while (this.pos < this.input.length) {
      const atIdx = this.input.indexOf('@', this.pos);
      if (atIdx === -1) break;
      this.pos = atIdx + 1;

      this.skipWsAndComments();
      const entryType = this.readIdentifier().toLowerCase();
      this.skipWsAndComments();

      const opener = this.input[this.pos];
      if (opener !== '{' && opener !== '(') {
        continue;
      }
      const closer = opener === '{' ? '}' : ')';

      if (entryType === 'comment' || entryType === 'preamble') {
        this.skipBalancedBlock(opener, closer);
        continue;
      }

      this.pos += 1; // consume opener
      this.skipWsAndComments();

      if (entryType === 'string') {
        const key = this.readIdentifier().toLowerCase();
        this.skipWsAndComments();
        if (this.input[this.pos] === '=') {
          this.pos += 1;
          const val = this.readValueExpression(closer);
          if (key) {
            this.strings.set(key, val);
          }
        }
        while (this.pos < this.input.length && this.input[this.pos] !== closer) {
          this.pos += 1;
        }
        if (this.input[this.pos] === closer) this.pos += 1;
        continue;
      }

      const citeKey = this.readIdentifier();
      this.skipWsAndComments();
      if (this.input[this.pos] === ',') {
        this.pos += 1;
      }

      const fields: Record<string, string> = {};
      while (this.pos < this.input.length) {
        this.skipWsAndComments();
        const ch = this.input[this.pos];
        if (!ch || ch === closer) {
          if (ch === closer) this.pos += 1;
          break;
        }
        if (ch === ',') {
          this.pos += 1;
          continue;
        }
        const fieldName = this.readIdentifier().toLowerCase();
        this.skipWsAndComments();
        if (this.input[this.pos] === '=') {
          this.pos += 1;
          const value = this.readValueExpression(closer);
          if (fieldName) {
            fields[fieldName] = value.trim();
          }
        } else {
          // Recover from malformed token inside entry
          this.pos += 1;
        }
      }

      entries.push({ entryType, citeKey, fields });
    }

    return entries;
  }
}

/**
 * Parse an offline BibTeX export string into normalized CSL-JSON CanonicalReference records.
 */
export function parseBibtex(input: string): CanonicalReference[] {
  const cleaned = input.replace(/^\uFEFF/, '');
  const scanner = new BibtexScanner(cleaned);
  const rawEntries = scanner.scanAll();

  return rawEntries.map((entry, idx) => {
    const f = entry.fields;

    let type: CslItemType = BIBTEX_TYPE_MAP[entry.entryType] ?? 'article';
    if (entry.entryType === 'misc' || entry.entryType === 'online' || entry.entryType === 'electronic') {
      type = f.url ? 'webpage' : 'article';
    }

    const authors = f.author ? splitTopLevelAnd(f.author).map(parseBibtexPerson) : [];
    const editors = f.editor ? splitTopLevelAnd(f.editor).map(parseBibtexPerson) : [];

    const doiInfo = normalizeDoi(f.doi ?? f.url);
    const pmid = normalizePmid(f.pmid);
    const mendeleyUuid =
      extractValidUuid(f.mendeley_uuid) ??
      extractValidUuid(f['mendeley-uuid']) ??
      extractValidUuid(f.uuid) ??
      null;

    const sourceRecordKey = entry.citeKey || mendeleyUuid || `bibtex:${idx + 1}`;
    const page = f.pages
      ? decodeLatexText(f.pages).replace(/--+/g, '-').replace(/–/g, '-')
      : undefined;

    const csl: CslItemData = {
      id: mendeleyUuid ?? sourceRecordKey,
      type,
      title: f.title ? decodeLatexText(f.title) : undefined,
      author: authors.length > 0 ? authors : undefined,
      editor: editors.length > 0 ? editors : undefined,
      'container-title': f.journal
        ? decodeLatexText(f.journal)
        : f.booktitle
          ? decodeLatexText(f.booktitle)
          : undefined,
      'container-title-short': f.shortjournal ? decodeLatexText(f.shortjournal) : undefined,
      issued: parseBibtexDate(f.year, f.month),
      DOI: doiInfo?.canonical,
      PMID: pmid ?? undefined,
      ISSN: f.issn?.trim() || undefined,
      ISBN: f.isbn?.trim() || undefined,
      URL: f.url?.trim() || undefined,
      volume: f.volume ? decodeLatexText(f.volume) : undefined,
      issue: f.number ? decodeLatexText(f.number) : f.issue ? decodeLatexText(f.issue) : undefined,
      page,
      publisher: f.publisher ? decodeLatexText(f.publisher) : undefined,
      'publisher-place': f.address
        ? decodeLatexText(f.address)
        : f.location
          ? decodeLatexText(f.location)
          : undefined,
      edition: f.edition ? decodeLatexText(f.edition) : undefined,
      abstract: f.abstract ? decodeLatexText(f.abstract) : undefined,
    };

    return {
      csl,
      mendeley_uuid: mendeleyUuid,
      doi: doiInfo?.lowercase ?? null,
      pmid,
      source_record_key: sourceRecordKey,
      source_kind: 'bibtex',
      raw_metadata: {
        entryType: entry.entryType,
        citeKey: entry.citeKey,
        ...f,
      },
    };
  });
}
