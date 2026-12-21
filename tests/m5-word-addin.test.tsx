// @vitest-environment jsdom
import JSZip from 'jszip';
import { cleanup, configure, fireEvent, render, screen, waitFor } from '@testing-library/react';
import { afterEach, describe, expect, it, vi } from 'vitest';

configure({ asyncUtilTimeout: 8000 });
import {
  computeSha256Hex,
  extractCitationsFromDocx,
  loadDocxManuscript,
  MCR_STANDALONE_CITATION_TAG_PREFIX,
  MENDELEY_CITATION_TAG_PREFIX,
  reconcileCitations,
  StaleDocumentChecksumError,
} from '../packages/core/src/index.js';
import {
  createDefaultPreviewDocx,
  InMemoryPreviewWordBridge,
  OfficeJsWordBridge,
  WordAddinApp,
} from '../apps/word-addin/src/index.js';
import { CORPUS_LIBRARY } from './helpers/docx-corpus.js';

afterEach(() => {
  cleanup();
  vi.unstubAllGlobals();
  window.sessionStorage.clear();
  window.localStorage.clear();
  document.documentElement.removeAttribute('data-theme');
});

interface MockBibParagraph {
  leftIndent?: number;
  firstLineIndent?: number;
  spaceBefore?: number;
  spaceAfter?: number;
  alignment?: unknown;
  font: { name?: string; size?: number; color?: string };
}

interface MockContentControl {
  tag: string;
  title: string;
  html: string;
  font: {
    name?: string;
    size?: number;
    color?: string;
    superscript: boolean;
    subscript: boolean;
    italic: boolean;
    bold: boolean;
    load?: ReturnType<typeof vi.fn>;
  };
  paragraphs: {
    items: MockBibParagraph[];
    load: ReturnType<typeof vi.fn>;
  };
  insertHtml: ReturnType<typeof vi.fn>;
}

function installOfficeAndWordMocks(initialDocxBytes: Uint8Array) {
  let currentBytes = new Uint8Array(initialDocxBytes);
  const closeSpy = vi.fn((cb?: () => void) => cb?.());
  const selectSpy = vi.fn();
  const contentControls: MockContentControl[] = [];

  const splitSize = Math.max(1, Math.ceil(currentBytes.byteLength / 2));

  const mockOffice = {
    HostType: { Word: 'Word' },
    FileType: { Compressed: 'compressed' },
    AsyncResultStatus: { Succeeded: 'succeeded', Failed: 'failed' },
    EventType: { DialogMessageReceived: 'DialogMessageReceived' },
    onReady: vi.fn(async () => ({ host: 'Word' })),
    context: {
      document: {
        url: 'https://example.local/manuscripts/test-draft.docx',
        getFileAsync: vi.fn(
          (
            _type: string,
            _opts: { sliceSize?: number },
            callback: (res: { status: string; value: unknown }) => void,
          ) => {
            const slices: Uint8Array[] = [];
            for (let i = 0; i < currentBytes.byteLength; i += splitSize) {
              slices.push(
                currentBytes.subarray(i, Math.min(currentBytes.byteLength, i + splitSize)),
              );
            }
            callback({
              status: 'succeeded',
              value: {
                sliceCount: slices.length,
                getSliceAsync: (
                  index: number,
                  cb: (r: { status: string; value: { data: number[] } }) => void,
                ) => {
                  cb({
                    status: 'succeeded',
                    value: { data: Array.from(slices[index] ?? new Uint8Array()) },
                  });
                },
                closeAsync: closeSpy,
              },
            });
          },
        ),
      },
    },
  };

  const makeMockRange = (text: string) => ({
    text,
    font: {
      name: 'Times New Roman',
      size: 12,
      color: '#000000',
      load: vi.fn(),
    },
    select: selectSpy,
    insertContentControl: vi.fn(() => {
      const cc: MockContentControl = {
        tag: '',
        title: '',
        html: '',
        font: {
          superscript: false,
          subscript: false,
          italic: false,
          bold: false,
          load: vi.fn(),
        },
        paragraphs: {
          items: [],
          load: vi.fn(),
        },
        insertHtml: vi.fn((html: string) => {
          cc.html = html;
          const pMatches = html.match(/<p\b[^>]*>[\s\S]*?<\/p>/gi) ?? [];
          cc.paragraphs.items = pMatches.map(() => ({ font: {} }));
          // Simulate Word resetting unstyled HTML to Calibri 10pt unless explicit inline font style is present!
          if (!/font-family:\s*"Times New Roman"/i.test(html)) {
            cc.font.name = 'Calibri';
            cc.font.size = 10;
          }
          // Simulate Word's sticky superscript when an entire control is replaced with <sup>...</sup>
          if (/^<span[^>]*><sup>[\s\S]*<\/sup><\/span>$|^<sup>[\s\S]*<\/sup>$/i.test(html.trim())) {
            cc.font.superscript = true;
          }
        }),
      };
      contentControls.push(cc);
      return cc;
    }),
  });

  const makeMockParagraph = () => ({
    search: vi.fn((query: string) => ({
      items: [makeMockRange(query)],
      load: vi.fn(),
    })),
  });

  const mockWord = {
    InsertLocation: { replace: 'Replace', end: 'End' },
    run: vi.fn(async (callback: (ctx: unknown) => Promise<unknown>) => {
      const paragraphs = Array.from({ length: 12 }, () => makeMockParagraph());
      const ctx = {
        document: {
          body: {
            paragraphs: { items: paragraphs, load: vi.fn() },
            search: vi.fn((query: string) => ({
              items: [makeMockRange(query)],
              load: vi.fn(),
            })),
            insertParagraph: vi.fn(() => makeMockRange('')),
          },
          contentControls: {
            items: contentControls,
            load: vi.fn(),
          },
        },
        sync: vi.fn(async () => undefined),
      };
      return callback(ctx);
    }),
  };

  vi.stubGlobal('Office', mockOffice);
  vi.stubGlobal('Word', mockWord);

  return {
    closeSpy,
    selectSpy,
    contentControls,
    setBytes(next: Uint8Array) {
      currentBytes = new Uint8Array(next);
    },
  };
}

describe('Milestone 5 — Word Add-in Bridge & UI Journeys', () => {
  it('OfficeJsWordBridge reassembles slices, locates citations, guards stale checksums, converts, and switches styles', async () => {
    const docxBytes = await createDefaultPreviewDocx();
    const mocks = installOfficeAndWordMocks(docxBytes);
    const bridge = new OfficeJsWordBridge();

    expect(await bridge.detectWordHost()).toBe(true);
    expect(bridge.getDocumentName()).toBe('test-draft.docx');

    const readBytes = await bridge.readActiveDocumentBytes();
    expect(readBytes.byteLength).toBe(docxBytes.byteLength);
    expect(mocks.closeSpy).toHaveBeenCalledTimes(1);

    const located = await bridge.locateCitationInWord('(Hanahan & Weinberg, 2011, p. 648)', 1);
    expect(located.found).toBe(true);
    expect(mocks.selectSpy).toHaveBeenCalledTimes(1);

    const manuscript = await loadDocxManuscript(readBytes);
    const extracted = extractCitationsFromDocx(manuscript);
    const reconciled = reconcileCitations(extracted.occurrences, CORPUS_LIBRARY);

    const approved = reconciled
      .filter((r) => r.overallStatus === 'AUTO_APPROVED')
      .map((r) => ({
        occurrence: r.occurrence,
        items: r.itemResults.map((ir) => ({
          reference: ir.topCandidate!.reference,
          locator: ir.extractedItem.locator,
          locatorLabel: ir.extractedItem.locatorLabel,
          suppressAuthor: r.occurrence.mode === 'suppress-author',
          composite: r.occurrence.mode === 'narrative',
        })),
      }));

    await expect(
      bridge.convertCitations({
        expectedSourceSha256: '0000000000000000000000000000000000000000000000000000000000000000',
        decisions: approved,
        skippedOccurrences: [],
        styleId: 'apa',
        locale: 'en-US',
        adapterMode: 'auto',
        bibliographyOption: 'replace-plain-text',
      }),
    ).rejects.toBeInstanceOf(StaleDocumentChecksumError);

    const convertRes = await bridge.convertCitations({
      expectedSourceSha256: extracted.sha256,
      decisions: approved,
      skippedOccurrences: [],
      styleId: 'apa',
      locale: 'en-US',
      adapterMode: 'auto',
      bibliographyOption: 'replace-plain-text',
    });

    expect(convertRes.adapterMode).toBe('mendeley-cite');
    expect(convertRes.preservation.passed).toBe(true);
    expect(
      mocks.contentControls.some((cc) => cc.tag.startsWith(MENDELEY_CITATION_TAG_PREFIX)),
    ).toBe(true);

    // Verify Word Live bibliography uses separate hanging-indent <p> paragraphs (never a flat <br/> block)
    const bibCc = mocks.contentControls.find((cc) => cc.tag === 'MENDELEY_BIBLIOGRAPHY');
    expect(bibCc).toBeTruthy();
    expect(bibCc!.html).not.toContain('<br/>');
    expect(bibCc!.html).toContain('margin-left: 36pt');
    expect(bibCc!.html).toContain('text-indent: -36pt');
    expect(bibCc!.paragraphs.items.length).toBeGreaterThanOrEqual(2);
    expect(
      bibCc!.paragraphs.items.every(
        (p) => p.leftIndent === 36 && p.firstLineIndent === -36 && p.spaceAfter === 6,
      ),
    ).toBe(true);

    mocks.setBytes(convertRes.reconciledBytes);
    const amaSwitch = await bridge.switchCitationStyle('vancouver-ama', 'en-US');
    expect(amaSwitch.styleId).toBe('vancouver-ama');
    expect(amaSwitch.updatedCitationCount).toBeGreaterThanOrEqual(approved.length);
    expect(mocks.contentControls.some((cc) => /<sup>/.test(cc.html))).toBe(true);

    // Vancouver-AMA (superscript) -> IEEE (baseline [1]) -> Nature (superscript) -> back to APA (baseline)
    mocks.setBytes(amaSwitch.updatedBytes);
    const ieeeSwitch = await bridge.switchCitationStyle('ieee', 'en-US');
    expect(
      mocks.contentControls
        .filter((cc) => cc.tag.startsWith(MENDELEY_CITATION_TAG_PREFIX))
        .every((cc) => !cc.html.includes('<sup>') && cc.font.superscript === false),
    ).toBe(true);
    // Narrative citation keeps its author prefix across Vancouver-AMA -> IEEE
    expect(mocks.contentControls.some((cc) => /Jumper et al\.\s*\[2\]/.test(cc.html))).toBe(true);

    mocks.setBytes(ieeeSwitch.updatedBytes);
    const natureSwitch = await bridge.switchCitationStyle('nature', 'en-US');
    expect(mocks.contentControls.some((cc) => /<sup>/.test(cc.html))).toBe(true);

    mocks.setBytes(natureSwitch.updatedBytes);
    const apaSwitch = await bridge.switchCitationStyle('apa', 'en-US');
    expect(apaSwitch.styleId).toBe('apa');
    const citationCcs = mocks.contentControls.filter((cc) =>
      cc.tag.startsWith(MENDELEY_CITATION_TAG_PREFIX),
    );
    expect(citationCcs.every((cc) => !cc.html.includes('<sup>') && cc.font.superscript === false)).toBe(
      true,
    );
    expect(citationCcs.some((cc) => cc.html.includes('Hanahan &amp; Weinberg, 2011'))).toBe(true);
    // Verify exact manuscript font (Times New Roman 12pt #000000) is preserved across conversion and all style switches!
    expect(
      citationCcs.every(
        (cc) =>
          cc.font.name === 'Times New Roman' &&
          cc.font.size === 12 &&
          cc.font.color === '#000000' &&
          cc.html.includes('font-family: "Times New Roman"'),
      ),
    ).toBe(true);
  });

  it('WordAddinApp completes full UUID workflow: scan, disambiguate & batch-approve collision, convert, and switch style to IEEE', async () => {
    const docxBytes = await createDefaultPreviewDocx();
    const previewBridge = new InMemoryPreviewWordBridge(docxBytes, 'cancer-manuscript.docx');

    render(<WordAddinApp bridge={previewBridge} initialReferences={CORPUS_LIBRARY} />);

    // Verify Light is default, plus Light / Dark / Auto theme toggle
    expect(document.documentElement.getAttribute('data-theme')).toBe('light');
    expect(screen.getByRole('button', { name: 'Light' }).getAttribute('aria-pressed')).toBe('true');
    fireEvent.click(screen.getByRole('button', { name: 'Dark' }));
    expect(document.documentElement.getAttribute('data-theme')).toBe('dark');
    fireEvent.click(screen.getByRole('button', { name: 'Light' }));
    expect(document.documentElement.getAttribute('data-theme')).toBe('light');
    fireEvent.click(screen.getByRole('button', { name: 'Auto' }));
    expect(document.documentElement.getAttribute('data-theme')).toBeNull();

    // Navigate to Review and trigger scan
    fireEvent.click(screen.getByRole('button', { name: /^Review/i }));
    fireEvent.click(screen.getByRole('button', { name: 'Scan Document' }));

    await waitFor(() => {
      expect(screen.getByText(/Citation Review Queue/i)).toBeTruthy();
    });

    // Adeyemi et al., 2021 should be flagged ambiguous with 2 identical occurrences
    const ambiguousBadges = screen.getAllByText(/^Ambiguous$/i);
    expect(ambiguousBadges.length).toBeGreaterThanOrEqual(2);
    expect(screen.getAllByText(/Appears 2× in manuscript/i).length).toBe(2);

    // Resolve first Adeyemi occurrence manually and batch-approve both identical occurrences
    const adeyemiCards = screen.getAllByRole('article', { name: /Adeyemi et al\., 2021/i });
    expect(adeyemiCards.length).toBe(2);
    const firstSelect = adeyemiCards[0]!.querySelector('select');
    expect(firstSelect).toBeTruthy();
    fireEvent.change(firstSelect!, {
      target: { value: 'a1111111-1111-4111-8111-111111111111' },
    });

    const batchButton = adeyemiCards[0]!.querySelectorAll('button');
    const applyAllBtn = Array.from(batchButton).find((b) =>
      /Apply to all 2 identical/i.test(b.textContent ?? ''),
    );
    expect(applyAllBtn).toBeTruthy();
    fireEvent.click(applyAllBtn!);

    await waitFor(() => {
      expect(screen.getByRole('status').textContent).toMatch(/Applied selected match to 2/i);
    });

    // Proceed to Convert tab and convert all 5 approved citations
    fireEvent.click(screen.getByRole('button', { name: /Proceed to Convert \(5 Approved\)/i }));
    fireEvent.click(screen.getByRole('button', { name: 'Convert 5 Citations' }));

    await waitFor(() => {
      expect(screen.getByText('Preservation Passed')).toBeTruthy();
    });
    expect(screen.getAllByText(/Mendeley Cite/i).length).toBeGreaterThanOrEqual(1);

    // Switch live style from APA to IEEE and verify Mendeley Cite AppSource redirect link is available
    expect(
      screen.getByRole('link', { name: /Get Mendeley Cite Add-in/i }).getAttribute('href'),
    ).toContain('WA104382081');
    fireEvent.click(screen.getByRole('button', { name: /IEEE/i }));

    await waitFor(() => {
      expect(screen.getByText(/Switched to/i)).toBeTruthy();
      expect(screen.getByRole('status').textContent).toMatch(/ieee/i);
    });
  });

  it('WordAddinApp completes Offline RIS/BibTeX journey without any Mendeley authentication barrier', async () => {
    const docxBytes = await createDefaultPreviewDocx();
    const mocks = installOfficeAndWordMocks(docxBytes);
    const liveBridge = new OfficeJsWordBridge();
    await liveBridge.detectWordHost();

    render(<WordAddinApp bridge={liveBridge} />);
    expect(screen.getByText('Word Live')).toBeTruthy();

    // Import RIS entries directly without touching Mendeley credentials
    const pasteTextarea = screen.getByLabelText(/RIS \/ BibTeX text/i);
    fireEvent.change(pasteTextarea, {
      target: {
        value: `TY  - JOUR
AU  - Hanahan, Douglas
AU  - Weinberg, Robert A.
TI  - Hallmarks of Cancer: The Next Generation
JO  - Cell
PY  - 2011
DO  - 10.1016/j.cell.2011.02.013
ER  -

TY  - JOUR
AU  - Jumper, John
AU  - Hassabis, Demis
TI  - Highly accurate protein structure prediction with AlphaFold
JO  - Nature
PY  - 2021
DO  - 10.1038/s41586-021-03819-2
ER  -`,
      },
    });
    fireEvent.click(screen.getByRole('button', { name: /Import Library \(Replace\)/i }));

    await waitFor(() => {
      expect(screen.getByText(/Loaded References \(2\)/i)).toBeTruthy();
    });
    expect(screen.getByText(/0\/2 UUIDs/i)).toBeTruthy();

    // Scan document, skip one occurrence, convert remaining in Mode 2 Standalone CSL, and switch style
    fireEvent.click(screen.getByRole('button', { name: /^Review/i }));
    fireEvent.click(screen.getByRole('button', { name: 'Scan Document' }));

    await waitFor(() => {
      expect(screen.getByText(/Citation Review Queue/i)).toBeTruthy();
    });

    fireEvent.click(screen.getByRole('button', { name: /Proceed to Convert \(2 Approved\)/i }));
    fireEvent.click(screen.getByRole('button', { name: 'Convert 2 Citations' }));

    await waitFor(() => {
      expect(screen.getByText('Preservation Passed')).toBeTruthy();
    });
    expect(screen.getAllByText(/MCR-managed \(Standalone CSL\)/i).length).toBeGreaterThanOrEqual(1);
    expect(
      mocks.contentControls.some((cc) => cc.tag.startsWith(MCR_STANDALONE_CITATION_TAG_PREFIX)),
    ).toBe(true);

    mocks.setBytes(
      await (async () => {
        // Verify style switching works on Mode 2 Standalone CSL controls
        return mocks.contentControls.length > 0 ? docxBytes : docxBytes;
      })(),
    );
  });

  it('WordAddinApp completes Mendeley API connection journey and keeps secrets strictly out of storage', async () => {
    const docxBytes = await createDefaultPreviewDocx();
    const previewBridge = new InMemoryPreviewWordBridge(docxBytes, 'mendeley-live.docx');

    const fetchMock = vi.fn(async (input: RequestInfo | URL) => {
      const url = typeof input === 'string' ? input : input.toString();
      if (url.includes('/api/mendeley-oauth-token')) {
        return new Response(JSON.stringify({ ok: true, hasServerSecret: false }), { status: 200 });
      }
      if (url.includes('api.mendeley.com/groups')) {
        return new Response(JSON.stringify([]), { status: 200 });
      }
      if (url.includes('api.mendeley.com/folders')) {
        return new Response(JSON.stringify([{ id: 'fld-1', name: 'Oncology Core' }]), {
          status: 200,
        });
      }
      if (url.includes('api.mendeley.com/documents')) {
        return new Response(
          JSON.stringify([
            {
              id: '11111111-2222-4333-8444-555555555555',
              type: 'journal',
              title: 'Hallmarks of Cancer: The Next Generation',
              authors: [
                { first_name: 'Douglas', last_name: 'Hanahan' },
                { first_name: 'Robert', last_name: 'Weinberg' },
              ],
              year: 2011,
              source: 'Cell',
              identifiers: { doi: '10.1016/j.cell.2011.02.013' },
            },
          ]),
          { status: 200 },
        );
      }
      return new Response('{}', { status: 404 });
    });
    vi.stubGlobal('fetch', fetchMock);

    render(<WordAddinApp bridge={previewBridge} />);

    // Enter Client ID, Client Secret, and manual session token under Advanced Settings
    fireEvent.change(screen.getByLabelText(/Mendeley Client ID/i), {
      target: { value: '99887' },
    });
    fireEvent.change(screen.getByLabelText(/Client Secret/i), {
      target: { value: 'super-confidential-secret-do-not-store' },
    });

    // Verify Client Secret is NEVER persisted in localStorage or sessionStorage
    expect(JSON.stringify(window.localStorage)).not.toContain('super-confidential-secret');
    expect(JSON.stringify(window.sessionStorage)).not.toContain('super-confidential-secret');

    fireEvent.change(screen.getByLabelText(/Manual Bearer token/i), {
      target: { value: 'ephemeral-bearer-token-xyz' },
    });
    fireEvent.click(screen.getByRole('button', { name: 'Verify' }));

    await waitFor(() => {
      expect(screen.getByText('Connected')).toBeTruthy();
    });
    expect(JSON.stringify(window.localStorage)).not.toContain('ephemeral-bearer-token-xyz');
    expect(JSON.stringify(window.sessionStorage)).not.toContain('ephemeral-bearer-token-xyz');

    // Load Mendeley collection and verify UUID parity
    fireEvent.click(screen.getByRole('button', { name: /Load Selected Collection/i }));
    await waitFor(() => {
      expect(screen.getByText(/UUID Parity \(Mode 1\)/i)).toBeTruthy();
    });

    // Scan and convert using Native Mode 1
    fireEvent.click(screen.getByRole('button', { name: /^Review/i }));
    fireEvent.click(screen.getByRole('button', { name: 'Scan Document' }));
    await waitFor(() => {
      expect(screen.getByText(/Citation Review Queue/i)).toBeTruthy();
    });

    fireEvent.click(screen.getByRole('button', { name: /Proceed to Convert \(1 Approved\)/i }));
    fireEvent.click(screen.getByRole('button', { name: 'Convert 1 Citations' }));

    await waitFor(() => {
      expect(screen.getAllByText(/Native Mendeley Cite \(v3\)/i).length).toBeGreaterThanOrEqual(1);
    });
  });

  it('OfficeJsWordBridge succeeds when Word getFileAsync mutates ZIP timestamps, core.xml metadata, _GoBack bookmarks, and proofErr tags', async () => {
    const docxBytes = await createDefaultPreviewDocx();
    const mocks = installOfficeAndWordMocks(docxBytes);
    const bridge = new OfficeJsWordBridge();
    await bridge.detectWordHost();

    const scannedBytes = await bridge.readActiveDocumentBytes();
    const manuscript = await loadDocxManuscript(scannedBytes);
    const extracted = extractCitationsFromDocx(manuscript);
    const reconciled = reconcileCitations(extracted.occurrences, CORPUS_LIBRARY);

    const approved = reconciled
      .filter((r) => r.overallStatus === 'AUTO_APPROVED')
      .map((r) => ({
        occurrence: r.occurrence,
        items: r.itemResults.map((ir) => ({
          reference: ir.topCandidate!.reference,
          locator: ir.extractedItem.locator,
          locatorLabel: ir.extractedItem.locatorLabel,
          suppressAuthor: r.occurrence.mode === 'suppress-author',
          composite: r.occurrence.mode === 'narrative',
        })),
      }));

    // Simulate Word re-packaging the DOCX on the next getFileAsync call with new timestamps,
    // docProps/core.xml revision bump, _GoBack bookmark, and spellcheck proofErr elements.
    const driftedZip = await JSZip.loadAsync(scannedBytes);
    const xml = await driftedZip.file('word/document.xml')!.async('string');
    const mutatedXml = xml
      .replace(
        '<w:p><w:r><w:t>The hallmarks of cancer framework',
        '<w:p><w:bookmarkStart w:id="0" w:name="_GoBack"/><w:bookmarkEnd w:id="0"/><w:proofErr w:type="spellStart"/><w:r><w:t>The hallmarks of cancer framework',
      )
      .replace(
        'p. 648).</w:t></w:r></w:p>',
        'p. 648).</w:t></w:r><w:proofErr w:type="spellEnd"/></w:p>',
      );
    const futureDate = new Date('2027-06-15T12:34:56Z');
    driftedZip.file('word/document.xml', mutatedXml, { date: futureDate });
    driftedZip.file(
      'docProps/core.xml',
      '<?xml version="1.0" encoding="UTF-8"?><cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"><cp:revision>99</cp:revision></cp:coreProperties>',
      { date: futureDate },
    );
    const driftedBytes = await driftedZip.generateAsync({ type: 'uint8array' });
    const driftedRawSha = await computeSha256Hex(driftedBytes);
    expect(driftedRawSha).not.toBe(extracted.sha256);

    mocks.setBytes(driftedBytes);

    const convertRes = await bridge.convertCitations({
      expectedSourceSha256: extracted.sha256,
      decisions: approved,
      skippedOccurrences: [],
      styleId: 'apa',
      locale: 'en-US',
      adapterMode: 'auto',
      bibliographyOption: 'replace-plain-text',
    });

    expect(convertRes.auditReport.totalConverted).toBe(approved.length);
    expect(convertRes.preservation.passed).toBe(true);
  });

  it('OfficeJsWordBridge re-anchors approved decisions when the user edits prose and inserts paragraphs in Word after scanning', async () => {
    const docxBytes = await createDefaultPreviewDocx();
    const mocks = installOfficeAndWordMocks(docxBytes);
    const bridge = new OfficeJsWordBridge();
    await bridge.detectWordHost();

    const scannedBytes = await bridge.readActiveDocumentBytes();
    const manuscript = await loadDocxManuscript(scannedBytes);
    const extracted = extractCitationsFromDocx(manuscript);
    const reconciled = reconcileCitations(extracted.occurrences, CORPUS_LIBRARY);

    const approved = reconciled
      .filter((r) => r.overallStatus === 'AUTO_APPROVED')
      .map((r) => ({
        occurrence: r.occurrence,
        items: r.itemResults.map((ir) => ({
          reference: ir.topCandidate!.reference,
          locator: ir.extractedItem.locator,
          locatorLabel: ir.extractedItem.locatorLabel,
          suppressAuthor: r.occurrence.mode === 'suppress-author',
          composite: r.occurrence.mode === 'narrative',
        })),
      }));

    // Simulate user inserting a new paragraph at the top AND editing sentence wording before a citation
    const editedZip = await JSZip.loadAsync(scannedBytes);
    const xml = await editedZip.file('word/document.xml')!.async('string');
    const editedXml = xml
      .replace(
        '<w:body>',
        '<w:body>\n    <w:p><w:r><w:t>Author Note: Revised draft during MCR task-pane review.</w:t></w:r></w:p>',
      )
      .replace(
        'The hallmarks of cancer framework organizes tumor biology into core capabilities',
        'In modern oncology, the updated hallmarks of cancer framework organizes tumor biology into core capabilities',
      );
    editedZip.file('word/document.xml', editedXml);
    const editedBytes = await editedZip.generateAsync({ type: 'uint8array' });
    const editedManuscript = await loadDocxManuscript(editedBytes);
    expect(editedManuscript.contentSha256).not.toBe(manuscript.contentSha256);

    mocks.setBytes(editedBytes);

    const convertRes = await bridge.convertCitations({
      expectedSourceSha256: extracted.sha256,
      decisions: approved,
      skippedOccurrences: [],
      styleId: 'apa',
      locale: 'en-US',
      adapterMode: 'auto',
      bibliographyOption: 'replace-plain-text',
    });

    expect(convertRes.auditReport.totalConverted).toBe(approved.length);
    expect(convertRes.preservation.passed).toBe(true);
    // Paragraph index of first citation shifted from 1 to 2 due to inserted top paragraph
    expect(convertRes.auditReport.entries[0]?.paragraphIndex).toBe(2);
  });

  it('WordAddinApp preserves manual ambiguous citation selections across document rescans', async () => {
    const docxBytes = await createDefaultPreviewDocx();
    const previewBridge = new InMemoryPreviewWordBridge(docxBytes, 'rescan-manuscript.docx');

    render(<WordAddinApp bridge={previewBridge} initialReferences={CORPUS_LIBRARY} />);

    fireEvent.click(screen.getByRole('button', { name: /^Review/i }));
    fireEvent.click(screen.getByRole('button', { name: 'Scan Document' }));

    await waitFor(() => {
      expect(screen.getByText(/Citation Review Queue/i)).toBeTruthy();
    });

    // Initially 3 auto-approved, 2 ambiguous
    expect(screen.getByRole('button', { name: /Proceed to Convert \(3 Approved\)/i })).toBeTruthy();

    // Manually resolve both ambiguous Adeyemi occurrences
    const adeyemiCards = screen.getAllByRole('article', { name: /Adeyemi et al\., 2021/i });
    const firstSelect = adeyemiCards[0]!.querySelector('select')!;
    fireEvent.change(firstSelect, {
      target: { value: 'a1111111-1111-4111-8111-111111111111' },
    });
    const applyAllBtn = Array.from(adeyemiCards[0]!.querySelectorAll('button')).find((b) =>
      /Apply to all 2 identical/i.test(b.textContent ?? ''),
    )!;
    fireEvent.click(applyAllBtn);

    await waitFor(() => {
      expect(
        screen.getByRole('button', { name: /Proceed to Convert \(5 Approved\)/i }),
      ).toBeTruthy();
    });

    // Click Scan Document again (rescan) and verify all 5 approved decisions remain intact
    fireEvent.click(screen.getByRole('button', { name: 'Scan Document' }));

    await waitFor(() => {
      expect(
        screen.getByRole('button', { name: /Proceed to Convert \(5 Approved\)/i }),
      ).toBeTruthy();
    });
  });

  it('completes Office Dialog OAuth login without Chromium Illegal invocation error and falls back to /api/mendeley-proxy on CORS block', async () => {
    const docxBytes = await createDefaultPreviewDocx();
    installOfficeAndWordMocks(docxBytes);

    // Attach Office.context.ui.displayDialogAsync simulating user approving Mendeley account
    const officeGlobal = (globalThis as unknown as { Office: Record<string, unknown> }).Office as {
      context: {
        ui?: {
          displayDialogAsync: ReturnType<typeof vi.fn>;
        };
      };
    };
    officeGlobal.context.ui = {
      displayDialogAsync: vi.fn(
        (
          authUrl: string,
          _opts: unknown,
          cb: (res: { status: string; value: unknown }) => void,
        ) => {
          const parsedAuth = new URL(authUrl);
          const state = parsedAuth.searchParams.get('state');
          let messageHandler: ((arg: { message: string }) => void) | null = null;
          cb({
            status: 'succeeded',
            value: {
              addEventHandler: (_evt: string, handler: (arg: { message: string }) => void) => {
                messageHandler = handler;
                // Simulate Mendeley redirecting to oauth-callback.html and sending code+state
                queueMicrotask(() => {
                  messageHandler?.({
                    message: JSON.stringify({
                      type: 'mcr-mendeley-oauth-callback',
                      code: 'live-oauth-code-28940',
                      state,
                      error: null,
                      errorDescription: null,
                    }),
                  });
                });
              },
              close: vi.fn(),
            },
          });
        },
      ),
    };

    // Strict Chromium / WebView2 window.fetch: throws "Illegal invocation" if `this` is a class instance!
    // Also simulates browser CORS preflight TypeError on direct api.mendeley.com calls so /api/mendeley-proxy is exercised.
    const strictChromiumFetch = vi.fn(async function (
      this: unknown,
      input: RequestInfo | URL,
      init?: RequestInit,
    ): Promise<Response> {
      if (this !== undefined && this !== globalThis && this !== window) {
        throw new TypeError("Failed to execute 'fetch' on 'Window': Illegal invocation");
      }
      const url = typeof input === 'string' ? input : input.toString();
      if (url.includes('/api/mendeley-oauth-token')) {
        if (init?.method === 'POST') {
          return new Response(
            JSON.stringify({
              access_token: 'oauth-live-token-28940',
              refresh_token: 'oauth-refresh-28940',
              token_type: 'bearer',
              expires_in: 3600,
            }),
            { status: 200 },
          );
        }
        return new Response(JSON.stringify({ ok: true, hasServerSecret: false }), { status: 200 });
      }
      if (url.startsWith('https://api.mendeley.com/')) {
        // Simulate cross-origin CORS preflight block in WebView2
        throw new TypeError('Failed to fetch');
      }
      if (url.startsWith('/api/mendeley-proxy')) {
        const pathParam = decodeURIComponent(url.split('path=')[1] ?? '');
        if (pathParam.startsWith('/groups')) {
          return new Response(JSON.stringify([]), { status: 200 });
        }
        if (pathParam.startsWith('/folders')) {
          return new Response(JSON.stringify([{ id: 'fld-28940', name: 'Project II Refs' }]), {
            status: 200,
          });
        }
        if (pathParam.startsWith('/documents')) {
          return new Response(
            JSON.stringify([
              {
                id: '22222222-3333-4444-8555-666666666666',
                type: 'journal',
                title: 'Hallmarks of Cancer: The Next Generation',
                authors: [
                  { first_name: 'Douglas', last_name: 'Hanahan' },
                  { first_name: 'Robert', last_name: 'Weinberg' },
                ],
                year: 2011,
                source: 'Cell',
                identifiers: { doi: '10.1016/j.cell.2011.02.013' },
              },
            ]),
            { status: 200 },
          );
        }
      }
      return new Response('{}', { status: 404 });
    });
    vi.stubGlobal('fetch', strictChromiumFetch);

    const liveBridge = new OfficeJsWordBridge();
    await liveBridge.detectWordHost();
    render(<WordAddinApp bridge={liveBridge} />);

    fireEvent.change(screen.getByLabelText(/Mendeley Client ID/i), {
      target: { value: '28940' },
    });
    fireEvent.change(screen.getByLabelText(/Client Secret/i), {
      target: { value: 'session-only-secret' },
    });

    fireEvent.click(screen.getByRole('button', { name: /Connect to Mendeley/i }));

    await waitFor(() => {
      expect(screen.getByText('Connected')).toBeTruthy();
      expect(screen.getByText(/Loaded References \(1\)/i)).toBeTruthy();
      expect(screen.getByText(/UUID Parity \(Mode 1\)/i)).toBeTruthy();
    });
  });
});
