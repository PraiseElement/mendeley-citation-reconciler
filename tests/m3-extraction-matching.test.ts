import { readFile } from 'node:fs/promises';
import { resolve } from 'node:path';
import { describe, expect, it } from 'vitest';
import {
  extractCitationsFromDocx,
  getDirectChildren,
  isolateCitationRunSpan,
  journalSimilarity,
  loadDocxManuscript,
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
});
