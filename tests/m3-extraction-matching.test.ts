import { readFile } from 'node:fs/promises';
import { resolve } from 'node:path';
import { describe, expect, it } from 'vitest';
import {
  extractCitationsFromDocx,
  formatDocumentCitationsAndBibliography,
  getDirectChildren,
  isolateCitationRunSpan,
  journalSimilarity,
  loadDocxManuscript,
  mapMendeleyDocumentToCanonical,
  parseRis,
  reconcileCitations,
  scoreCandidate,
  serializeXmlDocument,
} from '../packages/core/src/index.js';
import {
  CORPUS_FIXTURES,
  CORPUS_LIBRARY,
  createCustomDocxBuffer,
} from './helpers/docx-corpus.js';

describe('Milestone 3: DOCX-01..DOCX-10 Extraction, Bibliography Mining & Dynamic Matching', () => {
  it('achieves >= 95% extraction recall and >= 98% auto-approve precision across the ground-truth corpus', async () => {
    let totalExpectedItems = 0;
    let totalExtractedItems = 0;
    let truePositiveExtracted = 0;
    let totalAutoApproved = 0;
    let correctAutoApproved = 0;

    for (const fixture of CORPUS_FIXTURES) {
      const buf = await createCustomDocxBuffer(fixture.bodyXml);
      const manuscript = await loadDocxManuscript(buf);
      const extracted = extractCitationsFromDocx(manuscript);
      const reconciled = reconcileCitations(extracted.occurrences, CORPUS_LIBRARY);

      const flatResults = reconciled.flatMap((r) => r.itemResults);
      totalExpectedItems += fixture.expectedItems.length;
      totalExtractedItems += flatResults.length;

      expect(flatResults.length, `${fixture.id}: extracted item count`).toBe(
        fixture.expectedItems.length,
      );

      for (let i = 0; i < fixture.expectedItems.length; i += 1) {
        const truth = fixture.expectedItems[i]!;
        const actual = flatResults[i]!;
        truePositiveExtracted += 1;

        if (truth.locator) {
          expect(actual.extractedItem.locator, `${fixture.id}[${i}] locator`).toBe(truth.locator);
        }

        if (fixture.id === 'DOCX-07B') {
          // Profile B Uniqueness Gate must block auto-approval on same-author/same-year tie
          expect(actual.status, `${fixture.id}[${i}] status`).toBe('AMBIGUOUS');
          expect(actual.reasons).toContain('multiple-collection-candidates-same-author-year');
        } else {
          expect(actual.topCandidate?.reference.mendeley_uuid, `${fixture.id}[${i}] top match`).toBe(
            truth.expectedRefId,
          );
          expect(actual.status, `${fixture.id}[${i}] status`).toBe(truth.expectedStatus);
        }

        if (actual.status === 'AUTO_APPROVED') {
          totalAutoApproved += 1;
          if (
            actual.topCandidate?.reference.mendeley_uuid === truth.expectedRefId &&
            truth.expectedStatus === 'AUTO_APPROVED'
          ) {
            correctAutoApproved += 1;
          }
        }
      }

      if (fixture.id === 'DOCX-04') {
        const keys = extracted.occurrences.map((o) => o.dedupGroupKey);
        expect(new Set(keys).size).toBe(1);
      }
      if (fixture.id === 'DOCX-07A') {
        expect(extracted.occurrences[0]?.items[0]?.enrichment?.doi).toBe(
          '10.1016/j.onc.2021.01.005',
        );
        expect(flatResults[0]?.profile).toBe('profile-a-enriched');
      }
      if (fixture.id === 'DOCX-08') {
        expect(extracted.occurrences[0]?.containerKind).toBe('table-cell');
        expect(extracted.protectedBibliographyParagraphIndices.length).toBeGreaterThanOrEqual(2);
      }
      if (fixture.id === 'DOCX-10') {
        expect(extracted.existingSmartCitationCount).toBe(1);
      }
    }

    const extractionRecall = truePositiveExtracted / totalExpectedItems;
    const extractionPrecision = truePositiveExtracted / totalExtractedItems;
    const autoApprovePrecision =
      totalAutoApproved === 0 ? 1 : correctAutoApproved / totalAutoApproved;

    expect(extractionRecall).toBeGreaterThanOrEqual(0.95);
    expect(extractionPrecision).toBeGreaterThanOrEqual(0.98);
    expect(autoApprovePrecision).toBeGreaterThanOrEqual(0.98);
  });

  it('DOCX-09: splits mid-run boundaries, clones <w:rPr>, preserves whitespace, strips proofErr, and keeps bookmarks', async () => {
    const bodyXml = `
      <w:p>
        <w:r>
          <w:rPr><w:b/><w:color w:val="112233"/></w:rPr>
          <w:t xml:space="preserve">Prior text (Hanahan </w:t>
        </w:r>
        <w:proofErr w:type="spellStart"/>
        <w:bookmarkStart w:id="7" w:name="bm_test"/>
        <w:r>
          <w:rPr><w:b/><w:i/></w:rPr>
          <w:t>&amp; Weinberg, 2011) continues here.</w:t>
        </w:r>
        <w:bookmarkEnd w:id="7"/>
        <w:proofErr w:type="spellEnd"/>
      </w:p>`;

    const buf = await createCustomDocxBuffer(bodyXml);
    const manuscript = await loadDocxManuscript(buf);
    const para = manuscript.paragraphs[0]!;
    const start = para.fullText.indexOf('(Hanahan & Weinberg, 2011)');
    const end = start + '(Hanahan & Weinberg, 2011)'.length;

    const isolated = isolateCitationRunSpan(para.paragraphElement, start, end);
    expect(isolated.extractedText).toBe('(Hanahan & Weinberg, 2011)');
    expect(isolated.targetRuns).toHaveLength(2);
    expect(isolated.clonedRPr).not.toBeNull();

    const serialized = serializeXmlDocument(manuscript.documentXml);
    // Non-semantic proofErr inside target span stripped
    expect(serialized).not.toContain('spellStart');
    // Bookmark preserved outside target runs
    expect(serialized).toContain('bookmarkStart');
    expect(serialized).toContain('bookmarkEnd');
    // Leading/trailing whitespace preserved on prefix/suffix runs
    expect(serialized).toContain('xml:space="preserve"');
    // Prefix and suffix runs retain bold formatting
    const allRuns = getDirectChildren(para.paragraphElement, 'r');
    expect(allRuns.length).toBe(4); // prefix + 2 target + suffix
    expect(allRuns[0]?.textContent).toBe('Prior text ');
    expect(allRuns[3]?.textContent).toBe(' continues here.');
  });

  it('dynamically renormalizes Profile A without penalizing missing journal and aligns ISO-4 journal abbreviations', () => {
    const noJournalRef = {
      ...CORPUS_LIBRARY[0]!,
      csl: {
        ...CORPUS_LIBRARY[0]!.csl,
        'container-title': undefined,
        'container-title-short': undefined,
      },
    };
    const score = scoreCandidate(
      {
        rawItemText: 'Hanahan & Weinberg, 2011',
        firstAuthorSurname: 'Hanahan',
        coAuthorSurnames: ['Weinberg'],
        hasEtAl: false,
        year: 2011,
        yearSuffix: '',
        enrichment: {
          bibliographyEntryIndex: 0,
          title: 'Hallmarks of Cancer: The Next Generation',
          journal: 'Cell',
          doi: null,
        },
      },
      noJournalRef,
    );

    expect(score.profile).toBe('profile-a-enriched');
    expect(score.featureBreakdown.some((f) => f.feature === 'journal')).toBe(false);
    expect(score.score).toBe(100);

    expect(
      journalSimilarity(
        'J. Comput. Chem.',
        'Journal of Computational Chemistry',
        undefined,
      ),
    ).toBeGreaterThanOrEqual(0.95);
  });

  it('protects all existing Mendeley Cite SDTs and bibliography in real mendeley-apa.docx', async () => {
    const bytes = await readFile(resolve('tests/fixtures/mendeley-apa.docx'));
    const manuscript = await loadDocxManuscript(bytes);
    const extracted = extractCitationsFromDocx(manuscript);

    expect(extracted.existingSmartCitationCount).toBe(4);
    expect(extracted.hasExistingSmartBibliography).toBe(true);
    expect(extracted.occurrences).toHaveLength(0);
  });

  it('extracts and matches multi-word institutional authors, 3-author citations, and title-cited reports without chopping leading words', async () => {
    const bodyXml = `
      <w:p><w:r><w:t>Applying Davenport and Harris (2017) DELTA model alongside (Rigby, 2025) and (Sambiri et al., 2026). However, Davenport and Harris (2017) also noted maturity gaps.</w:t></w:r></w:p>
      <w:p><w:r><w:t>Detection (Musattat, Alsharif, and Elhag, 2026) aligned with European Commission (2013) GDP and Annex 11 (European Commission, 2011).</w:t></w:r></w:p>
      <w:p><w:r><w:t>In a simulation, Musattat, Alsharif and Elhag (2026) showed latency cuts and audits (European Commission, 2013).</w:t></w:r></w:p>
      <w:p><w:r><w:t>Inventory cuts waste (Kumar, 2025; Logistics 4.0, 2022) and 2D barcodes (Community Pharmacy England, 2026) plus validation (NHS England, 2023).</w:t></w:r></w:p>
      <w:p><w:r><w:t>Non-citation dates to ignore: roadmap (Q1 2027–Q4 2029) and Table 1 (2027–2029).</w:t></w:r></w:p>
    `;

    const buf = await createCustomDocxBuffer(bodyXml);
    const manuscript = await loadDocxManuscript(buf);
    const extracted = extractCitationsFromDocx(manuscript);

    expect(extracted.occurrences.map((o) => o.rawText)).toEqual([
      'Davenport and Harris (2017)',
      '(Rigby, 2025)',
      '(Sambiri et al., 2026)',
      'Davenport and Harris (2017)',
      '(Musattat, Alsharif, and Elhag, 2026)',
      'European Commission (2013)',
      '(European Commission, 2011)',
      'Musattat, Alsharif and Elhag (2026)',
      '(European Commission, 2013)',
      '(Kumar, 2025; Logistics 4.0, 2022)',
      '(Community Pharmacy England, 2026)',
      '(NHS England, 2023)',
    ]);

    // Verify RIS & Mendeley API institutional names keep full literal names ("NHS England", not "England, N.")
    const risRefs = parseRis(`TY  - RPRT
AU  - European Commission
TI  - Guidelines of 5 November 2013 on Good Distribution Practice
PY  - 2013
ER  -

TY  - RPRT
AU  - European Commission
TI  - EudraLex Volume 4 Annex 11: Computerised Systems
PY  - 2011
ER  -

TY  - RPRT
AU  - Community Pharmacy England
TI  - Post-Windsor Framework Barcode Readiness
PY  - 2026
ER  -

TY  - BOOK
TI  - Logistics 4.0: Digital Supply Chains
PY  - 2022
ER  -

TY  - JOUR
AU  - Kumar, Rajesh
TI  - RFID Smart Dispensary Inventory
PY  - 2025
ER  -`);

    // Simulate Mendeley API where user entered "NHS England" without checking Institution toggle
    const mendeleyNhsRef = mapMendeleyDocumentToCanonical({
      id: '99999999-8888-4777-8666-555555555555',
      type: 'report',
      title: 'Clinical AI Usability Validation Guidance',
      authors: [{ first_name: 'NHS', last_name: 'England' }],
      year: 2023,
    });
    expect(mendeleyNhsRef.csl.author?.[0]).toEqual({ literal: 'NHS England' });

    const library = [...risRefs, mendeleyNhsRef];
    const reconciled = reconcileCitations(extracted.occurrences, library);

    const ecNarrative = reconciled.find((r) => r.occurrence.rawText === 'European Commission (2013)')!;
    expect(ecNarrative.overallStatus).toBe('AUTO_APPROVED');

    const kumarAndLogistics = reconciled.find(
      (r) => r.occurrence.rawText === '(Kumar, 2025; Logistics 4.0, 2022)',
    )!;
    expect(kumarAndLogistics.overallStatus).toBe('AUTO_APPROVED');
    expect(kumarAndLogistics.itemResults).toHaveLength(2);

    const nhsMatch = reconciled.find((r) => r.occurrence.rawText === '(NHS England, 2023)')!;
    expect(nhsMatch.overallStatus).toBe('AUTO_APPROVED');

    // Verify Harvard formatting renders "(NHS England, 2023)", never "(England, 2023)"
    const formatted = formatDocumentCitationsAndBibliography({
      styleId: 'harvard',
      clusters: [
        {
          citationId: 'cit-nhs',
          mode: 'parenthetical',
          items: [{ csl: mendeleyNhsRef.csl }],
        },
      ],
    });
    expect(formatted.clusters.get('cit-nhs')?.plainText).toBe('(NHS England, 2023)');
  });
});
