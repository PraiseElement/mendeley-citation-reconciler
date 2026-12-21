// @vitest-environment jsdom
import JSZip from 'jszip';
import { cleanup, configure, fireEvent, render, screen, waitFor } from '@testing-library/react';
import { afterEach, describe, expect, it } from 'vitest';

configure({ asyncUtilTimeout: 8000 });
import {
  computeSha256Hex,
  MCR_STANDALONE_CITATION_TAG_PREFIX,
  MENDELEY_CITATION_TAG_PREFIX,
} from '../packages/core/src/index.js';
import {
  createSampleWebManuscriptDocx,
  WebApp,
  type WebExportPayload,
} from '../apps/web-app/src/index.js';

afterEach(() => {
  cleanup();
  document.documentElement.removeAttribute('data-theme');
});

async function buildSimpleOfflineDocx(): Promise<Uint8Array> {
  const zip = new JSZip();
  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>`,
  );
  zip.file(
    '_rels/.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`,
  );
  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:r><w:t>Recent work examined neural folding accuracy (Jumper et al., 2021).</w:t></w:r></w:p>
    <w:p><w:r><w:t>Classical hallmarks remain foundational (Hanahan &amp; Weinberg, 2011).</w:t></w:r></w:p>
    <w:p><w:r><w:t>References</w:t></w:r></w:p>
    <w:p><w:r><w:t>Hanahan, D., &amp; Weinberg, R. A. (2011). Hallmarks of Cancer: The Next Generation. </w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t>Cell</w:t></w:r><w:r><w:t>, 144(5), 646-674.</w:t></w:r></w:p>
  </w:body>
</w:document>`,
  );
  return zip.generateAsync({ type: 'uint8array' });
}

describe('Milestone 6 — Standalone Web App (Zero Word / Office.js Dependency)', () => {
  it('completes end-to-end browser workflow: demo load, preview, disambiguate & batch-approve, native Mode 1 convert, live APA->Vancouver switch, and DOCX/CSV/JSON exports', async () => {
    expect(typeof (globalThis as Record<string, unknown>).Office).toBe('undefined');
    expect(typeof (globalThis as Record<string, unknown>).Word).toBe('undefined');

    const exported: WebExportPayload[] = [];
    render(<WebApp onExport={(payload) => exported.push(payload)} />);

    // Verify Light is default, plus theme selector (Light / Dark / Auto)
    expect(document.documentElement.getAttribute('data-theme')).toBe('light');
    expect(screen.getByRole('button', { name: 'Light' }).getAttribute('aria-pressed')).toBe('true');
    fireEvent.click(screen.getByRole('button', { name: 'Dark' }));
    expect(document.documentElement.getAttribute('data-theme')).toBe('dark');
    fireEvent.click(screen.getByRole('button', { name: 'Light' }));
    expect(document.documentElement.getAttribute('data-theme')).toBe('light');

    // Validate non-.docx file rejection
    const badFile = new File(['not a docx'], 'legacy.pdf', { type: 'application/pdf' });
    fireEvent.change(screen.getByLabelText(/Drag and drop a \.docx manuscript/i), {
      target: { files: [badFile] },
    });
    expect(screen.getByRole('alert').textContent).toMatch(/Unsupported file/i);

    // Load built-in demo manuscript & UUID-backed Mendeley library
    fireEvent.click(screen.getByRole('button', { name: /Load Demo Manuscript & Library/i }));

    await waitFor(() => {
      expect(screen.getByText(/Immutable Source Snapshot/i)).toBeTruthy();
    });

    const originalBytes = await createSampleWebManuscriptDocx();
    const expectedSha = await computeSha256Hex(originalBytes);
    expect(screen.getByText(expectedSha)).toBeTruthy();
    expect(screen.getByText(/Mined references/i)).toBeTruthy();

    // Navigate to Review tab
    fireEvent.click(screen.getByRole('button', { name: /3\. Review \(6\)/i }));
    await waitFor(() => {
      expect(screen.getByText(/Citation Review Queue \(6\/6\)/i)).toBeTruthy();
    });

    // Click "Preview in Manuscript" on the first occurrence
    const previewButtons = screen.getAllByRole('button', { name: /Preview in Manuscript/i });
    fireEvent.click(previewButtons[0]!);
    await waitFor(() => {
      expect(screen.getByText(/Selected Citation/i)).toBeTruthy();
    });

    // Resolve ambiguous Adeyemi et al., 2021 collision and batch-approve both identical occurrences
    const adeyemiCards = screen.getAllByRole('article', { name: /Adeyemi et al\., 2021/i });
    expect(adeyemiCards.length).toBe(2);
    const selectEl = adeyemiCards[0]!.querySelector('select');
    expect(selectEl).toBeTruthy();
    fireEvent.change(selectEl!, {
      target: { value: 'a1111111-1111-4111-8111-111111111111' },
    });

    const applyAllBtn = Array.from(adeyemiCards[0]!.querySelectorAll('button')).find((b) =>
      /Apply to all 2 identical/i.test(b.textContent ?? ''),
    );
    expect(applyAllBtn).toBeTruthy();
    fireEvent.click(applyAllBtn!);

    await waitFor(() => {
      expect(screen.getByRole('status').textContent).toMatch(/Applied selected match to 2/i);
    });

    // Navigate to Convert & Export and convert all 6 approved citations
    fireEvent.click(
      screen.getByRole('button', { name: /Proceed to Convert & Export \(6 Approved\)/i }),
    );
    fireEvent.click(screen.getByRole('button', { name: 'Convert 6 Citations' }));

    await waitFor(() => {
      expect(screen.getByText('Preservation Passed')).toBeTruthy();
    });
    expect(screen.getAllByText(/Mendeley Cite/i).length).toBeGreaterThanOrEqual(1);
    expect(screen.getByText('Converted 6')).toBeTruthy();

    // Switch live citation style APA -> Vancouver inside browser
    fireEvent.click(screen.getByRole('button', { name: /^Vancouver$/i }));
    await waitFor(() => {
      expect(screen.getByRole('status').textContent).toMatch(/Switched citation style to vancouver/i);
    });
    await waitFor(() => {
      expect(screen.getByText(/Formatted In-Text Citations Preview \(vancouver\)/i)).toBeTruthy();
    });
    expect(
      screen.getByRole('link', { name: /Open Mendeley Cite on AppSource/i }).getAttribute('href'),
    ).toContain('WA104382081');

    // Trigger DOCX, CSV, and JSON exports
    fireEvent.click(screen.getByRole('button', { name: /Download Reconciled \.docx/i }));
    fireEvent.click(screen.getByRole('button', { name: /Export Audit CSV/i }));
    fireEvent.click(screen.getByRole('button', { name: /Export Audit JSON/i }));

    expect(exported.map((e) => e.kind)).toEqual(['docx', 'csv', 'json']);
    const docxExport = exported.find((e) => e.kind === 'docx')!;
    const csvExport = exported.find((e) => e.kind === 'csv')!;
    const jsonExport = exported.find((e) => e.kind === 'json')!;

    expect(docxExport.content).toBeInstanceOf(Uint8Array);
    expect((docxExport.content as Uint8Array).byteLength).toBeGreaterThan(0);

    const outZip = await JSZip.loadAsync(docxExport.content as Uint8Array);
    const outDocXml = await outZip.file('word/document.xml')!.async('string');
    expect(outDocXml).toContain(MENDELEY_CITATION_TAG_PREFIX);
    expect(outZip.file('word/webextensions/webextension1.xml')).toBeTruthy();

    expect(typeof csvExport.content).toBe('string');
    expect(csvExport.content as string).toContain('occurrence_id,paragraph_index,action');
    expect(typeof jsonExport.content).toBe('string');
    const parsedJson = JSON.parse(jsonExport.content as string) as {
      totalConverted: number;
      sourceSha256: string;
    };
    expect(parsedJson.totalConverted).toBe(6);
    expect(parsedJson.sourceSha256).toBe(expectedSha);
  }, 15_000);

  it('honestly falls back to Mode 2 (MCR-managed Standalone CSL) with zero spoofed webextension1.xml on offline RIS imports and supports Skip decision', async () => {
    const exported: WebExportPayload[] = [];
    render(<WebApp onExport={(payload) => exported.push(payload)} />);

    const bytes = await buildSimpleOfflineDocx();
    const file = new File([new Uint8Array(bytes)], 'offline-draft.docx', {
      type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    });
    const fileInput = screen.getByLabelText(/Drag and drop a \.docx manuscript/i);
    fireEvent.change(fileInput, { target: { files: [file] } });

    await waitFor(() => {
      expect(screen.getByText(/Immutable Source Snapshot/i)).toBeTruthy();
    });

    // Import offline RIS records without Mendeley UUIDs
    fireEvent.click(screen.getByRole('button', { name: /Continue to Reference Library/i }));
    const risTextarea = screen.getByLabelText(/Or paste RIS \/ BibTeX entries/i);
    fireEvent.change(risTextarea, {
      target: {
        value: `TY  - JOUR
AU  - Jumper, John
AU  - Evans, Richard
AU  - Hassabis, Demis
TI  - Highly accurate protein structure prediction with AlphaFold
JO  - Nature
PY  - 2021
ER  -

TY  - JOUR
AU  - Hanahan, Douglas
AU  - Weinberg, Robert A.
TI  - Hallmarks of Cancer: The Next Generation
JO  - Cell
PY  - 2011
ER  -`,
      },
    });
    fireEvent.click(screen.getByRole('button', { name: /Import Library \(Replace\)/i }));

    await waitFor(() => {
      expect(screen.getByText(/Offline Records — Mode 2 Standalone CSL/i)).toBeTruthy();
    });

    // Proceed to Review, skip one citation and keep one approved, then convert
    fireEvent.click(screen.getByRole('button', { name: /Continue to Review/i }));
    await waitFor(() => {
      expect(screen.getByText(/Citation Review Queue \(2\/2\)/i)).toBeTruthy();
    });

    const skipButtons = screen.getAllByRole('button', { name: /^Skip$/i });
    fireEvent.click(skipButtons[1]!);

    fireEvent.click(
      screen.getByRole('button', { name: /Proceed to Convert & Export \(1 Approved\)/i }),
    );
    fireEvent.click(screen.getByRole('button', { name: 'Convert 1 Citations' }));

    await waitFor(() => {
      expect(
        screen.getAllByText(/MCR-managed \(Standalone CSL\)/i).length,
      ).toBeGreaterThanOrEqual(1);
    });
    expect(screen.getByText(/Fallback Reason:/i)).toBeTruthy();
    expect(screen.getByText('Preservation Passed')).toBeTruthy();

    fireEvent.click(screen.getByRole('button', { name: /Download Reconciled \.docx/i }));
    expect(exported).toHaveLength(1);
    const outZip = await JSZip.loadAsync(exported[0]!.content as Uint8Array);
    const outDocXml = await outZip.file('word/document.xml')!.async('string');

    expect(outDocXml).toContain(MCR_STANDALONE_CITATION_TAG_PREFIX);
    expect(outDocXml).not.toContain(MENDELEY_CITATION_TAG_PREFIX);
    expect(outZip.file('word/webextensions/webextension1.xml')).toBeNull();
  });
});
