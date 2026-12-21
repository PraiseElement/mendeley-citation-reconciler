import { readFile } from 'node:fs/promises';
import { resolve } from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import {
  applyReconciledCitationsToDocx,
  computeSha256Hex,
  decodeMendeleyCitationTag,
  encodeMendeleyCitationTag,
  exportAuditReportCsv,
  exportAuditReportJson,
  extractCitationsFromDocx,
  listSupportedCslStyles,
  loadDocxManuscript,
  MCR_STANDALONE_BIBLIOGRAPHY_TAG,
  MCR_STANDALONE_CITATION_TAG_PREFIX,
  MENDELEY_BIBLIOGRAPHY_TAG,
  MENDELEY_CITATION_TAG_PREFIX,
  parseRis,
  reconcileCitations,
  StaleDocumentChecksumError,
  switchDocxCitationStyle,
  type ApprovedCitationDecision,
  type CanonicalReference,
} from '../packages/core/src/index.js';
import { inspectDocxBuffer } from '../scripts/inspect-mendeley.js';
import { CORPUS_LIBRARY } from './helpers/docx-corpus.js';

function buildDecisionsFromReconciled(
  reconciled: ReturnType<typeof reconcileCitations>,
): ApprovedCitationDecision[] {
  return reconciled.map((occResult) => ({
    occurrence: occResult.occurrence,
    items: occResult.itemResults.map((ir) => ({
      reference: ir.topCandidate!.reference,
      locator: ir.extractedItem.locator,
      locatorLabel: ir.extractedItem.locatorLabel,
      prefix: ir.extractedItem.prefix,
      suppressAuthor: occResult.occurrence.mode === 'suppress-author',
      composite: occResult.occurrence.mode === 'narrative',
    })),
    confidenceScores: occResult.itemResults.map((ir) => ir.topCandidate?.score ?? null),
  }));
}

async function createManuscriptZip(options: {
  bodyXml: string;
  includeMedia?: boolean;
  includeFootnotes?: boolean;
}): Promise<Uint8Array> {
  const zip = new JSZip();
  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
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
    'word/styles.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
</w:styles>`,
  );
  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    ${options.bodyXml}
    <w:sectPr/>
  </w:body>
</w:document>`,
  );
  if (options.includeMedia) {
    zip.file('word/media/image1.png', new Uint8Array([137, 80, 78, 71, 13, 10, 26, 10, 0, 0, 0, 1]));
  }
  if (options.includeFootnotes) {
    zip.file(
      'word/footnotes.xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:footnote w:id="1"><w:p><w:r><w:t>Preserved footnote text.</w:t></w:r></w:p></w:footnote>
</w:footnotes>`,
    );
  }
  return zip.generateAsync({ type: 'uint8array' });
}

describe('Milestone 4: Native Mendeley Cite Adapter, Standalone CSL Fallback & OOXML Preservation', () => {
  const plainManuscriptBody = `
    <w:p><w:r><w:t>Cancer metabolism drives growth (Hanahan &amp; Weinberg, 2011; Vander Heiden et al., 2009).</w:t></w:r></w:p>
    <w:p><w:r><w:t>Single citation context (Vander Heiden et al., 2009).</w:t></w:r></w:p>
    <w:p><w:r><w:t>In a landmark study, Jumper et al. (2021) transformed structural biology.</w:t></w:r></w:p>
    <w:p><w:r><w:t>Docking score details (Trott &amp; Olson, 2010, p. 455).</w:t></w:r></w:p>
    <w:p><w:r><w:t>References</w:t></w:r></w:p>
    <w:p><w:r><w:t>Hanahan, D., &amp; Weinberg, R. A. (2011). Hallmarks of Cancer: The Next Generation. Cell, 144(5), 646–674. https://doi.org/10.1016/j.cell.2011.02.013</w:t></w:r></w:p>
    <w:p><w:r><w:t>Jumper, J., Evans, R., Žídek, A., &amp; Hassabis, D. (2021). Highly accurate protein structure prediction with AlphaFold. Nature, 596(7873), 583–589. https://doi.org/10.1038/s41586-021-03819-2</w:t></w:r></w:p>
    <w:p><w:r><w:t>Trott, O., &amp; Olson, A. J. (2010). AutoDock Vina: Improving the speed and accuracy of docking with a new scoring function, efficient optimization, and multithreading. Journal of Computational Chemistry, 31(2), 455–461. https://doi.org/10.1002/jcc.21334</w:t></w:r></w:p>
    <w:p><w:r><w:t>Vander Heiden, M. G., Cantley, L. C., &amp; Thompson, C. B. (2009). Understanding the Warburg Effect: The Metabolic Requirements of Cell Proliferation. Science, 324(5930), 1029–1033. https://doi.org/10.1126/science.1160809</w:t></w:r></w:p>
  `;

  it('writes genuine Mendeley Cite v3 SDTs, MENDELEY_BIBLIOGRAPHY, and webextension1.xml when live UUIDs are present', async () => {
    const sourceBytes = await createManuscriptZip({ bodyXml: plainManuscriptBody });
    const manuscript = await loadDocxManuscript(sourceBytes);
    const extracted = extractCitationsFromDocx(manuscript);
    const reconciled = reconcileCitations(extracted.occurrences, CORPUS_LIBRARY);
    expect(reconciled).toHaveLength(4);

    const result = await applyReconciledCitationsToDocx({
      originalBytes: sourceBytes,
      expectedSourceSha256: manuscript.sha256,
      decisions: buildDecisionsFromReconciled(reconciled),
      styleId: 'apa',
      adapterMode: 'auto',
      bibliographyOption: 'replace-plain-text',
    });

    expect(result.adapterMode).toBe('mendeley-cite');
    expect(result.managedLabel).toBe('Native Mendeley Cite (v3)');
    expect(result.fallbackReason).toBeNull();
    expect(result.preservation.passed).toBe(true);
    expect(result.preservation.discrepancies).toEqual([]);

    // Verify with Milestone 1's inspectDocxBuffer
    const inspected = await inspectDocxBuffer(result.reconciledBytes, 'reconciled-mendeley.docx');
    const citeSdts = inspected.sdts.filter((s) => s.tag?.startsWith(MENDELEY_CITATION_TAG_PREFIX));
    const bibSdts = inspected.sdts.filter((s) => s.tag === MENDELEY_BIBLIOGRAPHY_TAG);
    expect(citeSdts).toHaveLength(4);
    expect(bibSdts).toHaveLength(1);

    // Check narrative composite and page locator persisted cleanly
    const narrativePayload = decodeMendeleyCitationTag(citeSdts[2]!.tag!);
    expect(narrativePayload?.properties.mode).toBe('composite');
    const locatorPayload = decodeMendeleyCitationTag(citeSdts[3]!.tag!);
    expect(locatorPayload?.citationItems[0]?.label).toBe('page');
    expect(locatorPayload?.citationItems[0]?.locator).toBe('455');

    // Verify webextension1.xml + taskpanes.xml + _rels/.rels + [Content_Types].xml
    const webExt = inspected.webExtensions.find((w) => w.path === 'word/webextensions/webextension1.xml');
    expect(webExt).toBeDefined();
    expect(webExt?.decodedXml).toContain('wa104382081');
    expect(webExt?.decodedXml).toContain('MENDELEY_CITATIONS');
    expect(webExt?.decodedXml).toContain('https://www.zotero.org/styles/apa');
    expect(inspected.highlightedRels.some((r) => r.target.includes('webextensions/taskpanes.xml'))).toBe(true);

    // Check originalBytes untouched
    expect(await computeSha256Hex(sourceBytes)).toBe(result.sourceSha256);
    expect(result.outputSha256).not.toBe(result.sourceSha256);
  });

  it('honestly falls back to CslStandaloneAdapter when offline RIS references lack Mendeley UUIDs', async () => {
    const ris = `TY  - JOUR
ID  - offline-1
AU  - Hanahan, Douglas
AU  - Weinberg, Robert A.
TI  - Hallmarks of Cancer: The Next Generation
JO  - Cell
PY  - 2011
DO  - 10.1016/j.cell.2011.02.013
ER  - 
`;
    const offlineRefs: CanonicalReference[] = parseRis(ris);
    expect(offlineRefs[0]?.mendeley_uuid).toBeNull();

    const sourceBytes = await createManuscriptZip({
      bodyXml: `<w:p><w:r><w:t>Claim (Hanahan &amp; Weinberg, 2011).</w:t></w:r></w:p>`,
    });
    const manuscript = await loadDocxManuscript(sourceBytes);
    const extracted = extractCitationsFromDocx(manuscript);
    const reconciled = reconcileCitations(extracted.occurrences, offlineRefs);

    const result = await applyReconciledCitationsToDocx({
      originalBytes: sourceBytes,
      decisions: buildDecisionsFromReconciled(reconciled),
      styleId: 'apa',
      adapterMode: 'auto',
      bibliographyOption: 'append-if-missing',
    });

    expect(result.adapterMode).toBe('csl-standalone');
    expect(result.managedLabel).toBe('MCR-managed (Standalone CSL)');
    expect(result.fallbackReason).toContain('lack live Mendeley Document UUIDs');
    expect(result.preservation.passed).toBe(true);

    const inspected = await inspectDocxBuffer(result.reconciledBytes, 'reconciled-standalone.docx');
    const mcrSdts = inspected.sdts.filter((s) =>
      s.tag?.startsWith(MCR_STANDALONE_CITATION_TAG_PREFIX),
    );
    const mcrBibSdts = inspected.sdts.filter((s) => s.tag === MCR_STANDALONE_BIBLIOGRAPHY_TAG);
    expect(mcrSdts).toHaveLength(1);
    expect(mcrSdts[0]?.alias).toBe('MCR Citation (Standalone CSL)');
    expect(mcrBibSdts).toHaveLength(1);
    // Must NEVER spoof Mendeley Cite webextension state
    expect(inspected.webExtensions).toHaveLength(0);
  });

  it('switches styles across APA, Vancouver, Vancouver-AMA, IEEE, Harvard, Nature, and back on the REAL mendeley-apa.docx fixture', async () => {
    const realApaBytes = await readFile(resolve('tests/fixtures/mendeley-apa.docx'));

    // 1. APA -> Vancouver
    const vanRes = await switchDocxCitationStyle(realApaBytes, 'vancouver');
    expect(vanRes.updatedCitationCount).toBe(4);
    expect(vanRes.updatedBibliography).toBe(true);
    const vanInspected = await inspectDocxBuffer(vanRes.updatedBytes, 'real-vancouver.docx');
    expect(vanInspected.sdts[0]?.innerText).toBe('(1,2)');
    expect(vanInspected.sdts[1]?.innerText).toBe('(2)');

    // 2. Vancouver -> Vancouver-AMA (superscript)
    const amaRes = await switchDocxCitationStyle(vanRes.updatedBytes, 'vancouver-ama');
    const amaZip = await JSZip.loadAsync(amaRes.updatedBytes);
    const amaDocXml = await amaZip.file('word/document.xml')!.async('string');
    expect(amaDocXml).toContain('w:vertAlign w:val="superscript"');
    const amaWebExt = await amaZip.file('word/webextensions/webextension1.xml')!.async('string');
    expect(amaWebExt).toContain('https://www.zotero.org/styles/vancouver-ama');

    // 3. Vancouver-AMA -> IEEE (must clear superscript completely)
    const ieeeRes = await switchDocxCitationStyle(amaRes.updatedBytes, 'ieee');
    const ieeeZip = await JSZip.loadAsync(ieeeRes.updatedBytes);
    const ieeeDocXml = await ieeeZip.file('word/document.xml')!.async('string');
    expect(ieeeDocXml).not.toContain('w:vertAlign w:val="superscript"');
    const ieeeInspected = await inspectDocxBuffer(ieeeRes.updatedBytes, 'real-ieee.docx');
    expect(ieeeInspected.sdts[0]?.innerText).toContain('[1]');
    expect(ieeeInspected.sdts[0]?.innerText).toContain('[2]');

    // 4. IEEE -> Harvard (must have zero superscript)
    const harvardRes = await switchDocxCitationStyle(ieeeRes.updatedBytes, 'harvard');
    const harvardZip = await JSZip.loadAsync(harvardRes.updatedBytes);
    expect(await harvardZip.file('word/document.xml')!.async('string')).not.toContain(
      'w:vertAlign w:val="superscript"',
    );
    const harvardInspected = await inspectDocxBuffer(harvardRes.updatedBytes, 'real-harvard.docx');
    expect(harvardInspected.sdts[0]?.innerText).toContain('and');
    expect(harvardInspected.sdts[0]?.innerText).toContain('2011');

    // 5. Harvard -> Nature (superscript)
    const natureRes = await switchDocxCitationStyle(harvardRes.updatedBytes, 'nature');
    const natureZip = await JSZip.loadAsync(natureRes.updatedBytes);
    expect(await natureZip.file('word/document.xml')!.async('string')).toContain(
      'w:vertAlign w:val="superscript"',
    );

    // 6. Nature -> back to APA (round-trip UUID invariance + zero residual superscript!)
    const backToApaRes = await switchDocxCitationStyle(natureRes.updatedBytes, 'apa');
    const backToApaZip = await JSZip.loadAsync(backToApaRes.updatedBytes);
    expect(await backToApaZip.file('word/document.xml')!.async('string')).not.toContain(
      'w:vertAlign w:val="superscript"',
    );
    const backInspected = await inspectDocxBuffer(backToApaRes.updatedBytes, 'real-back-apa.docx');
    expect(backInspected.sdts[0]?.innerText).toContain('Hanahan & Weinberg, 2011');
    expect(backInspected.sdts[0]?.innerText).toContain('Vander Heiden et al., 2009');
    expect(backInspected.sdts[3]?.innerText).toBe('(Trott & Olson, 2010, p. 455)');

    const origUuids = new Set(
      (await inspectDocxBuffer(realApaBytes, 'orig.docx')).sdts.flatMap((s) => s.payloads.uuids),
    );
    const backUuids = new Set(backInspected.sdts.flatMap((s) => s.payloads.uuids));
    // All 4 real paper UUIDs preserved verbatim across 6 consecutive style switches
    for (const uuid of [
      '1c7866b7-ee52-3182-b47f-0fadd72aaf14',
      '66a50997-89be-33fb-a9d7-8c20716704b8',
      '63c23052-51f8-3cb7-8ecf-55cba08f1146',
      'e94fa8d4-7e04-389a-8e70-9c8787f0ab9c',
    ]) {
      expect(origUuids.has(uuid)).toBe(true);
      expect(backUuids.has(uuid)).toBe(true);
    }
  });

  it('switches sequentially across all 16 built-in CSL styles and back to APA with exact superscript/baseline discipline', async () => {
    const allStyles = listSupportedCslStyles();
    expect(allStyles).toHaveLength(16);

    const superscriptKeys = new Set(['vancouver-ama', 'nature', 'acs', 'the-lancet']);
    let currentBytes: Uint8Array = new Uint8Array(
      await readFile(resolve('tests/fixtures/mendeley-apa.docx')),
    );

    for (const style of allStyles) {
      const switched = await switchDocxCitationStyle(currentBytes, style.key);
      expect(switched.updatedCitationCount).toBe(4);
      expect(switched.updatedBibliography).toBe(true);

      const zip = await JSZip.loadAsync(switched.updatedBytes);
      const docXml = await zip.file('word/document.xml')!.async('string');
      if (superscriptKeys.has(style.key)) {
        expect(docXml, `${style.key} should use superscript`).toContain(
          'w:vertAlign w:val="superscript"',
        );
      } else {
        expect(docXml, `${style.key} must not contain superscript`).not.toContain(
          'w:vertAlign w:val="superscript"',
        );
      }
      currentBytes = switched.updatedBytes;
    }

    const finalApa = await switchDocxCitationStyle(currentBytes, 'apa');
    const finalZip = await JSZip.loadAsync(finalApa.updatedBytes);
    expect(await finalZip.file('word/document.xml')!.async('string')).not.toContain(
      'w:vertAlign w:val="superscript"',
    );
    const finalInspected = await inspectDocxBuffer(finalApa.updatedBytes, 'final-apa-16.docx');
    expect(finalInspected.sdts[3]?.innerText).toBe('(Trott & Olson, 2010, p. 455)');
  });

  it('passes OOXML torture-test preservation, enforces stale checksum guard, and exports CSV/JSON audit reports', async () => {
    const existingMendeleyTag = encodeMendeleyCitationTag({
      citationID: 'MENDELEY_CITATION_existing-01',
      properties: { noteIndex: 0 },
      isEdited: false,
      manualOverride: {
        isManuallyOverridden: false,
        citeprocText: '(Trott &#38; Olson, 2010)',
        manualOverrideText: '',
      },
      citationItems: [
        {
          id: 'e94fa8d4-7e04-389a-8e70-9c8787f0ab9c',
          itemData: CORPUS_LIBRARY[3]!.csl,
          isTemporary: false,
        },
      ],
    });

    const tortureBody = `
      <w:p>
        <w:commentRangeStart w:id="10"/>
        <w:bookmarkStart w:id="1" w:name="bm_1"/>
        <w:r><w:t>First (Smith, 2020), second (Hanahan &amp; Weinberg, 2011), and third (Jumper et al., 2021).</w:t></w:r>
        <w:bookmarkEnd w:id="1"/>
        <w:commentRangeEnd w:id="10"/>
        <w:ins w:id="2" w:author="Reviewer"><w:r><w:t xml:space="preserve"> Added text.</w:t></w:r></w:ins>
        <w:del w:id="3" w:author="Reviewer"><w:r><w:delText>Deleted.</w:delText></w:r></w:del>
        <w:r><w:footnoteReference w:id="1"/></w:r>
      </w:p>
      <w:p>
        <w:sdt>
          <w:sdtPr><w:tag w:val="${existingMendeleyTag}"/></w:sdtPr>
          <w:sdtContent><w:r><w:t>(Trott &amp; Olson, 2010)</w:t></w:r></w:sdtContent>
        </w:sdt>
        <w:r><w:t xml:space="preserve"> and equation </w:t></w:r>
        <m:oMath><m:r><m:t>E=mc^2</m:t></m:r></m:oMath>
        <w:r><w:t xml:space="preserve"> and field </w:t></w:r>
        <w:r><w:fldChar w:fldCharType="begin"/></w:r>
        <w:r><w:instrText> PAGE </w:instrText></w:r>
        <w:r><w:fldChar w:fldCharType="separate"/></w:r>
        <w:r><w:t>1</w:t></w:r>
        <w:r><w:fldChar w:fldCharType="end"/></w:r>
      </w:p>
      <w:tbl><w:tr><w:tc><w:p><w:r><w:t>Cell data</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
    `;

    const sourceBytes = await createManuscriptZip({
      bodyXml: tortureBody,
      includeMedia: true,
      includeFootnotes: true,
    });

    // Stale checksum guard must reject mismatched SHA-256
    await expect(
      applyReconciledCitationsToDocx({
        originalBytes: sourceBytes,
        expectedSourceSha256: '0000000000000000000000000000000000000000000000000000000000000000',
        decisions: [],
        styleId: 'apa',
      }),
    ).rejects.toThrow(StaleDocumentChecksumError);

    const manuscript = await loadDocxManuscript(sourceBytes);
    const extracted = extractCitationsFromDocx(manuscript);
    const reconciled = reconcileCitations(extracted.occurrences, CORPUS_LIBRARY);
    expect(reconciled).toHaveLength(3); // 3 plain-text in one paragraph, existing SDT skipped

    const result = await applyReconciledCitationsToDocx({
      originalBytes: sourceBytes,
      expectedSourceSha256: manuscript.sha256,
      decisions: buildDecisionsFromReconciled(reconciled),
      styleId: 'apa',
      bibliographyOption: 'append-if-missing',
    });

    expect(result.preservation.passed).toBe(true);
    expect(result.preservation.xmlWellFormed).toBe(true);
    expect(result.preservation.discrepancies).toEqual([]);
    expect(result.preservation.byteIdenticalParts).toContain('word/media/image1.png');
    expect(result.preservation.byteIdenticalParts).toContain('word/footnotes.xml');
    expect(result.preservation.byteIdenticalParts).toContain('word/styles.xml');
    expect(result.preservation.countsAfter.smartCitationSdts).toBe(4); // 1 existing + 3 new

    // Verify CSV & JSON audit exports
    const csv = exportAuditReportCsv(result.auditReport);
    const csvLines = csv.split('\n');
    expect(csvLines).toHaveLength(4); // header + 3 converted rows
    expect(csvLines[0]).toContain('mendeley_uuids');
    expect(csv).toContain('Native Mendeley Cite (v3)');

    const jsonParsed = JSON.parse(exportAuditReportJson(result.auditReport)) as typeof result.auditReport;
    expect(jsonParsed.totalConverted).toBe(3);
    expect(jsonParsed.preservationPassed).toBe(true);
  });

  it('formats bibliography entries with Mendeley-grade hanging indentation, spacing, and tab stops across author-date and numbered styles', async () => {
    const docxBytes = await createManuscriptZip({
      bodyXml: `
        <w:p><w:r><w:t>Cancer biology framework (Hanahan &amp; Weinberg, 2011) and AlphaFold structure prediction (Jumper et al., 2021).</w:t></w:r></w:p>
      `,
    });
    const manuscript = await loadDocxManuscript(docxBytes);
    const extracted = extractCitationsFromDocx(manuscript);
    const reconciled = reconcileCitations(extracted.occurrences, CORPUS_LIBRARY);

    const decisions = reconciled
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

    const apaRes = await applyReconciledCitationsToDocx({
      originalBytes: docxBytes,
      decisions,
      styleId: 'apa',
      adapterMode: 'auto',
      bibliographyOption: 'append-if-missing',
    });

    const apaZip = await JSZip.loadAsync(apaRes.reconciledBytes);
    const apaXml = await apaZip.file('word/document.xml')!.async('string');
    const apaBibStart = apaXml.indexOf('MENDELEY_BIBLIOGRAPHY');
    expect(apaBibStart).toBeGreaterThan(-1);
    const apaBibSlice = apaXml.slice(apaBibStart);
    expect(apaBibSlice).toContain('w:left="720"');
    expect(apaBibSlice).toContain('w:hanging="720"');
    expect(apaBibSlice).toContain('w:after="120"');
    expect(apaBibSlice).toContain('w:val="left"');

    // Switch to Vancouver (numbered flush style) -> 480 twips hanging indent + matching left tab stop
    const vanRes = await switchDocxCitationStyle(apaRes.reconciledBytes, 'vancouver');
    const vanZip = await JSZip.loadAsync(vanRes.updatedBytes);
    const vanXml = await vanZip.file('word/document.xml')!.async('string');
    const vanBibStart = vanXml.indexOf('MENDELEY_BIBLIOGRAPHY');
    expect(vanBibStart).toBeGreaterThan(-1);
    const vanBibSlice = vanXml.slice(vanBibStart);
    expect(vanBibSlice).toContain('w:left="480"');
    expect(vanBibSlice).toContain('w:hanging="480"');
    expect(vanBibSlice).toContain('w:pos="480"');
    expect(vanBibSlice).toContain('w:after="120"');
  });
});
