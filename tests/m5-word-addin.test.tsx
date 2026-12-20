// @vitest-environment jsdom
import { cleanup, fireEvent, render, screen, waitFor } from '@testing-library/react';
import { afterEach, describe, expect, it, vi } from 'vitest';
import {
  extractCitationsFromDocx,
  loadDocxManuscript,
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
});

interface MockContentControl {
  tag: string;
  title: string;
  html: string;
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
              slices.push(currentBytes.subarray(i, Math.min(currentBytes.byteLength, i + splitSize)));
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
    select: selectSpy,
    insertContentControl: vi.fn(() => {
      const cc: MockContentControl = {
        tag: '',
        title: '',
        html: '',
        insertHtml: vi.fn((html: string) => {
          cc.html = html;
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

describe('Milestone 5 — Word Add-in Bridge & UI', () => {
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

    // Verify stale checksum rejection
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

    // Valid conversion writes native Mendeley Cite v3 Content Controls + bibliography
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

    // Update mocked live document to converted bytes, then switch style APA -> Vancouver-AMA
    mocks.setBytes(convertRes.reconciledBytes);
    const switchRes = await bridge.switchCitationStyle('vancouver-ama', 'en-US');
    expect(switchRes.styleId).toBe('vancouver-ama');
    expect(switchRes.updatedCitationCount).toBeGreaterThanOrEqual(approved.length);
    expect(mocks.contentControls.some((cc) => /<sup>|1/.test(cc.html))).toBe(true);
  });

  it('WordAddinApp completes full preview workflow: scan, disambiguate & batch-approve collision, convert, and switch style to IEEE', async () => {
    const docxBytes = await createDefaultPreviewDocx();
    const previewBridge = new InMemoryPreviewWordBridge(docxBytes, 'cancer-manuscript.docx');

    render(<WordAddinApp bridge={previewBridge} initialReferences={CORPUS_LIBRARY} />);

    // Navigate to Scan & Review and trigger scan
    fireEvent.click(screen.getByRole('button', { name: /2\. Scan & Review/i }));
    fireEvent.click(screen.getByRole('button', { name: 'Scan Document' }));

    await waitFor(() => {
      expect(screen.getByText(/Citation Review Queue/i)).toBeTruthy();
    });

    // Adeyemi et al., 2021 should be flagged ambiguous with 2 identical occurrences
    const ambiguousBadges = screen.getAllByText(/⚠ Ambiguous/i);
    expect(ambiguousBadges.length).toBeGreaterThanOrEqual(2);
    expect(screen.getAllByText(/↺ Appears 2× in manuscript/i).length).toBe(2);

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
      expect(screen.getByText(/✓ Preservation Passed/i)).toBeTruthy();
    });
    expect(screen.getAllByText(/Mendeley Cite/i).length).toBeGreaterThanOrEqual(1);

    // Switch live style from APA to IEEE
    fireEvent.click(screen.getByRole('button', { name: /IEEE/i }));

    await waitFor(() => {
      expect(screen.getByText(/Switched to/i)).toBeTruthy();
      expect(screen.getByRole('status').textContent).toMatch(/ieee/i);
    });
  });
});
