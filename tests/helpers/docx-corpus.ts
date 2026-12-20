import JSZip from 'jszip';
import {
  encodeMendeleyCitationTag,
  type CanonicalReference,
  type ReconciliationStatus,
} from '../../packages/core/src/index.js';

export async function createCustomDocxBuffer(bodyInnerXml: string): Promise<Uint8Array> {
  const zip = new JSZip();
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
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"
            xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    ${bodyInnerXml}
  </w:body>
</w:document>`,
  );
  return zip.generateAsync({ type: 'uint8array' });
}

export const CORPUS_LIBRARY: CanonicalReference[] = [
  {
    mendeley_uuid: '1c7866b7-ee52-3182-b47f-0fadd72aaf14',
    doi: '10.1016/j.cell.2011.02.013',
    pmid: '21376230',
    source_record_key: '1c7866b7-ee52-3182-b47f-0fadd72aaf14',
    source_kind: 'mendeley-api',
    csl: {
      id: '1c7866b7-ee52-3182-b47f-0fadd72aaf14',
      type: 'article-journal',
      title: 'Hallmarks of Cancer: The Next Generation',
      author: [
        { family: 'Hanahan', given: 'Douglas', 'non-dropping-particle': '' },
        { family: 'Weinberg', given: 'Robert A.', 'non-dropping-particle': '' },
      ],
      'container-title': 'Cell',
      'container-title-short': 'Cell',
      issued: { 'date-parts': [[2011, 3]] },
      volume: '144',
      issue: '5',
      page: '646-674',
      DOI: '10.1016/j.cell.2011.02.013',
    },
  },
  {
    mendeley_uuid: '66a50997-89be-33fb-a9d7-8c20716704b8',
    doi: '10.1126/science.1160809',
    pmid: '19460998',
    source_record_key: '66a50997-89be-33fb-a9d7-8c20716704b8',
    source_kind: 'mendeley-api',
    csl: {
      id: '66a50997-89be-33fb-a9d7-8c20716704b8',
      type: 'article-journal',
      title: 'Understanding the Warburg Effect: The Metabolic Requirements of Cell Proliferation',
      author: [
        { family: 'Heiden', given: 'Matthew G.', 'non-dropping-particle': 'Vander' },
        { family: 'Cantley', given: 'Lewis C.', 'non-dropping-particle': '' },
        { family: 'Thompson', given: 'Craig B.', 'non-dropping-particle': '' },
      ],
      'container-title': 'Science',
      'container-title-short': 'Science',
      issued: { 'date-parts': [[2009, 5, 22]] },
      volume: '324',
      issue: '5930',
      page: '1029-1033',
      DOI: '10.1126/science.1160809',
    },
  },
  {
    mendeley_uuid: '63c23052-51f8-3cb7-8ecf-55cba08f1146',
    doi: '10.1038/s41586-021-03819-2',
    pmid: '34265844',
    source_record_key: '63c23052-51f8-3cb7-8ecf-55cba08f1146',
    source_kind: 'mendeley-api',
    csl: {
      id: '63c23052-51f8-3cb7-8ecf-55cba08f1146',
      type: 'article-journal',
      title: 'Highly accurate protein structure prediction with AlphaFold',
      author: [
        { family: 'Jumper', given: 'John', 'non-dropping-particle': '' },
        { family: 'Evans', given: 'Richard', 'non-dropping-particle': '' },
        { family: 'Žídek', given: 'Augustin', 'non-dropping-particle': '' },
        { family: 'Hassabis', given: 'Demis', 'non-dropping-particle': '' },
      ],
      'container-title': 'Nature',
      'container-title-short': 'Nature',
      issued: { 'date-parts': [[2021, 8, 26]] },
      volume: '596',
      issue: '7873',
      page: '583-589',
      DOI: '10.1038/s41586-021-03819-2',
    },
  },
  {
    mendeley_uuid: 'e94fa8d4-7e04-389a-8e70-9c8787f0ab9c',
    doi: '10.1002/jcc.21334',
    pmid: '19499576',
    source_record_key: 'e94fa8d4-7e04-389a-8e70-9c8787f0ab9c',
    source_kind: 'mendeley-api',
    csl: {
      id: 'e94fa8d4-7e04-389a-8e70-9c8787f0ab9c',
      type: 'article-journal',
      title:
        'AutoDock Vina: Improving the speed and accuracy of docking with a new scoring function, efficient optimization, and multithreading',
      author: [
        { family: 'Trott', given: 'Oleg', 'non-dropping-particle': '' },
        { family: 'Olson', given: 'Arthur J.', 'non-dropping-particle': '' },
      ],
      'container-title': 'Journal of Computational Chemistry',
      'container-title-short': 'J. Comput. Chem.',
      issued: { 'date-parts': [[2010, 1, 30]] },
      volume: '31',
      issue: '2',
      page: '455-461',
      DOI: '10.1002/jcc.21334',
    },
  },
  // Same-author / same-year collision pair
  {
    mendeley_uuid: 'a1111111-1111-4111-8111-111111111111',
    doi: '10.1016/j.onc.2021.01.005',
    pmid: null,
    source_record_key: 'a1111111-1111-4111-8111-111111111111',
    source_kind: 'mendeley-api',
    csl: {
      id: 'a1111111-1111-4111-8111-111111111111',
      type: 'article-journal',
      title: 'Metabolic Biomarkers in Triple-Negative Breast Cancer',
      author: [
        { family: 'Adeyemi', given: 'Kemi', 'non-dropping-particle': '' },
        { family: 'Mensah', given: 'Peter', 'non-dropping-particle': '' },
        { family: 'Okafor', given: 'Tunde', 'non-dropping-particle': '' },
      ],
      'container-title': 'Oncology Letters',
      issued: { 'date-parts': [[2021]] },
      DOI: '10.1016/j.onc.2021.01.005',
    },
  },
  {
    mendeley_uuid: 'a2222222-2222-4222-8222-222222222222',
    doi: '10.1016/j.cardio.2021.04.012',
    pmid: null,
    source_record_key: 'a2222222-2222-4222-8222-222222222222',
    source_kind: 'mendeley-api',
    csl: {
      id: 'a2222222-2222-4222-8222-222222222222',
      type: 'article-journal',
      title: 'Cardiovascular Risk Stratification in West Africa',
      author: [
        { family: 'Adeyemi', given: 'Kemi', 'non-dropping-particle': '' },
        { family: 'Bello', given: 'Sadiq', 'non-dropping-particle': '' },
        { family: 'Nwosu', given: 'Chidi', 'non-dropping-particle': '' },
      ],
      'container-title': 'Lancet Global Health',
      issued: { 'date-parts': [[2021]] },
      DOI: '10.1016/j.cardio.2021.04.012',
    },
  },
  {
    mendeley_uuid: 'a3333333-3333-4333-8333-333333333333',
    doi: '10.1000/adeyemi.2019',
    pmid: null,
    source_record_key: 'a3333333-3333-4333-8333-333333333333',
    source_kind: 'mendeley-api',
    csl: {
      id: 'a3333333-3333-4333-8333-333333333333',
      type: 'article-journal',
      title: 'Baseline Proteomic Screening in Solid Tumors',
      author: [{ family: 'Adeyemi', given: 'Kemi', 'non-dropping-particle': '' }],
      'container-title': 'Bioinformatics',
      issued: { 'date-parts': [[2019]] },
      DOI: '10.1000/adeyemi.2019',
    },
  },
  {
    mendeley_uuid: 'a4444444-4444-4444-8444-444444444444',
    doi: '10.1000/adeyemi.2020',
    pmid: null,
    source_record_key: 'a4444444-4444-4444-8444-444444444444',
    source_kind: 'mendeley-api',
    csl: {
      id: 'a4444444-4444-4444-8444-444444444444',
      type: 'article-journal',
      title: 'Longitudinal Proteomic Follow-Up in Solid Tumors',
      author: [{ family: 'Adeyemi', given: 'Kemi', 'non-dropping-particle': '' }],
      'container-title': 'Bioinformatics',
      issued: { 'date-parts': [[2020]] },
      DOI: '10.1000/adeyemi.2020',
    },
  },
  {
    mendeley_uuid: 'b1111111-1111-4111-8111-111111111111',
    doi: null,
    pmid: null,
    source_record_key: 'b1111111-1111-4111-8111-111111111111',
    source_kind: 'mendeley-api',
    csl: {
      id: 'b1111111-1111-4111-8111-111111111111',
      type: 'book',
      title: 'Nobel Lecture on the Equation of State for Gases and Liquids',
      author: [{ family: 'Waals', given: 'Johannes D.', 'non-dropping-particle': 'van der' }],
      issued: { 'date-parts': [[1910]] },
    },
  },
  {
    mendeley_uuid: 'b2222222-2222-4222-8222-222222222222',
    doi: '10.1000/oconnor.2022',
    pmid: null,
    source_record_key: 'b2222222-2222-4222-8222-222222222222',
    source_kind: 'mendeley-api',
    csl: {
      id: 'b2222222-2222-4222-8222-222222222222',
      type: 'article-journal',
      title: 'Enzyme Kinetics in Hypoxic Microenvironments',
      author: [
        { family: "O'Connor", given: 'Maria', 'non-dropping-particle': '' },
        { family: 'García-López', given: 'Elena', 'non-dropping-particle': '' },
      ],
      'container-title': 'FEBS Letters',
      issued: { 'date-parts': [[2022]] },
      DOI: '10.1000/oconnor.2022',
    },
  },
  {
    mendeley_uuid: 'c1111111-1111-4111-8111-111111111111',
    doi: null,
    pmid: null,
    source_record_key: 'c1111111-1111-4111-8111-111111111111',
    source_kind: 'mendeley-api',
    csl: {
      id: 'c1111111-1111-4111-8111-111111111111',
      type: 'report',
      title: 'Global Cancer Report',
      author: [{ literal: 'World Health Organization' }],
      issued: { 'date-parts': [[2022]] },
    },
  },
  {
    mendeley_uuid: 'd1111111-1111-4111-8111-111111111111',
    doi: '10.1000/smith.2020',
    pmid: null,
    source_record_key: 'd1111111-1111-4111-8111-111111111111',
    source_kind: 'mendeley-api',
    csl: {
      id: 'd1111111-1111-4111-8111-111111111111',
      type: 'article-journal',
      title: 'Targeted Screening Assays for Kinase Inhibitors',
      author: [{ family: 'Smith', given: 'Jane', 'non-dropping-particle': '' }],
      'container-title': 'ACS Chemical Biology',
      issued: { 'date-parts': [[2020]] },
      DOI: '10.1000/smith.2020',
    },
  },
];

export interface ExpectedCitationItemTruth {
  expectedRefId: string;
  expectedStatus: ReconciliationStatus;
  locator?: string;
}

export interface CorpusFixtureCase {
  id: string;
  description: string;
  bodyXml: string;
  expectedItems: ExpectedCitationItemTruth[];
}

const mendeleyTagSample = encodeMendeleyCitationTag({
  citationID: 'MENDELEY_CITATION_test-0001',
  properties: { noteIndex: 0 },
  isEdited: false,
  manualOverride: {
    isManuallyOverridden: false,
    citeprocText: '(Hanahan &#38; Weinberg, 2011)',
    manualOverrideText: '',
  },
  citationItems: [
    {
      id: '1c7866b7-ee52-3182-b47f-0fadd72aaf14',
      itemData: CORPUS_LIBRARY[0]!.csl,
      isTemporary: false,
    },
  ],
});

export const CORPUS_FIXTURES: CorpusFixtureCase[] = [
  {
    id: 'DOCX-01',
    description: 'APA & Harvard parentheticals split across fragmented runs, proofErr, and italic et al.',
    bodyXml: `
      <w:p>
        <w:r><w:t xml:space="preserve">Cancer metabolism drives growth </w:t></w:r>
        <w:r w:rsidR="00112233"><w:t>(Vander </w:t></w:r>
        <w:proofErr w:type="spellStart"/>
        <w:r w:rsidR="00112234"><w:t>Heiden</w:t></w:r>
        <w:proofErr w:type="spellEnd"/>
        <w:r><w:t xml:space="preserve"> </w:t></w:r>
        <w:r><w:rPr><w:i/></w:rPr><w:t>et al.</w:t></w:r>
        <w:r><w:t>, 2009). Later assays confirmed this (Smith 2020).</w:t></w:r>
      </w:p>`,
    expectedItems: [
      { expectedRefId: '66a50997-89be-33fb-a9d7-8c20716704b8', expectedStatus: 'AUTO_APPROVED' },
      { expectedRefId: 'd1111111-1111-4111-8111-111111111111', expectedStatus: 'AUTO_APPROVED' },
    ],
  },
  {
    id: 'DOCX-02',
    description: 'Multi-source semicolon group, see/e.g. prefix, and multi-year shorthand',
    bodyXml: `
      <w:p>
        <w:r><w:t>Key hallmarks are established (see Hanahan &amp; Weinberg, 2011; Jumper et al., 2021) and replicated (Adeyemi, 2019, 2020).</w:t></w:r>
      </w:p>`,
    expectedItems: [
      { expectedRefId: '1c7866b7-ee52-3182-b47f-0fadd72aaf14', expectedStatus: 'AUTO_APPROVED' },
      { expectedRefId: '63c23052-51f8-3cb7-8ecf-55cba08f1146', expectedStatus: 'AUTO_APPROVED' },
      { expectedRefId: 'a3333333-3333-4333-8333-333333333333', expectedStatus: 'AUTO_APPROVED' },
      { expectedRefId: 'a4444444-4444-4444-8444-444444444444', expectedStatus: 'AUTO_APPROVED' },
    ],
  },
  {
    id: 'DOCX-03',
    description: 'Narrative & possessive narrative citations with false-positive non-citation traps',
    bodyXml: `
      <w:p>
        <w:r><w:t>Jumper et al. (2021) solved structure prediction, extending Hanahan and Weinberg (2011) and van der Waals (1910). Trott and Olson's (2010) algorithm remains widely used.</w:t></w:r>
      </w:p>
      <w:p>
        <w:r><w:t>Traps to ignore: Figure 1 (2020), Table 2 (2021), In (2020), and significant differences (p &lt; 0.05; n = 2020).</w:t></w:r>
      </w:p>`,
    expectedItems: [
      { expectedRefId: '63c23052-51f8-3cb7-8ecf-55cba08f1146', expectedStatus: 'AUTO_APPROVED' },
      { expectedRefId: '1c7866b7-ee52-3182-b47f-0fadd72aaf14', expectedStatus: 'AUTO_APPROVED' },
      { expectedRefId: 'b1111111-1111-4111-8111-111111111111', expectedStatus: 'AUTO_APPROVED' },
      { expectedRefId: 'e94fa8d4-7e04-389a-8e70-9c8787f0ab9c', expectedStatus: 'AUTO_APPROVED' },
    ],
  },
  {
    id: 'DOCX-04',
    description: 'Repeated occurrences across paragraphs share dedupGroupKey',
    bodyXml: `
      <w:p><w:r><w:t>First mention (Smith, 2020).</w:t></w:r></w:p>
      <w:p><w:r><w:t>Second mention (Smith, 2020).</w:t></w:r></w:p>
      <w:p><w:r><w:t>Third mention (Smith, 2020).</w:t></w:r></w:p>`,
    expectedItems: [
      { expectedRefId: 'd1111111-1111-4111-8111-111111111111', expectedStatus: 'AUTO_APPROVED' },
      { expectedRefId: 'd1111111-1111-4111-8111-111111111111', expectedStatus: 'AUTO_APPROVED' },
      { expectedRefId: 'd1111111-1111-4111-8111-111111111111', expectedStatus: 'AUTO_APPROVED' },
    ],
  },
  {
    id: 'DOCX-05',
    description: 'Page, range, Harvard colon, and figure locators',
    bodyXml: `
      <w:p><w:r><w:t>Docking score details (Trott &amp; Olson, 2010, p. 455), review range (Hanahan &amp; Weinberg, 2011, pp. 650–652), colon style (Smith, 2020: 42), and graphic (WHO, 2022, Fig. 2).</w:t></w:r></w:p>`,
    expectedItems: [
      { expectedRefId: 'e94fa8d4-7e04-389a-8e70-9c8787f0ab9c', expectedStatus: 'AUTO_APPROVED', locator: '455' },
      { expectedRefId: '1c7866b7-ee52-3182-b47f-0fadd72aaf14', expectedStatus: 'AUTO_APPROVED', locator: '650-652' },
      { expectedRefId: 'd1111111-1111-4111-8111-111111111111', expectedStatus: 'AUTO_APPROVED', locator: '42' },
      { expectedRefId: 'c1111111-1111-4111-8111-111111111111', expectedStatus: 'AUTO_APPROVED', locator: '2' },
    ],
  },
  {
    id: 'DOCX-06',
    description: 'Misspelled surname and year mismatch force AMBIGUOUS (zero false auto-approvals)',
    bodyXml: `
      <w:p><w:r><w:t>Typo citation (Hanahn &amp; Weinberg, 2011) and wrong year (Jumper et al., 2020).</w:t></w:r></w:p>`,
    expectedItems: [
      { expectedRefId: '1c7866b7-ee52-3182-b47f-0fadd72aaf14', expectedStatus: 'AMBIGUOUS' },
      { expectedRefId: '63c23052-51f8-3cb7-8ecf-55cba08f1146', expectedStatus: 'AMBIGUOUS' },
    ],
  },
  {
    id: 'DOCX-07A',
    description: 'Same-author/same-year collision resolved cleanly by plain-text References mining (Profile A)',
    bodyXml: `
      <w:p><w:r><w:t>Biomarker evidence strongly supports metabolic targeting (Adeyemi et al., 2021).</w:t></w:r></w:p>
      <w:p><w:r><w:t>References</w:t></w:r></w:p>
      <w:p>
        <w:r><w:t xml:space="preserve">Adeyemi, K., Mensah, P., &amp; Okafor, T. (2021). Metabolic Biomarkers in Triple-Negative Breast Cancer. </w:t></w:r>
        <w:r><w:rPr><w:i/></w:rPr><w:t>Oncology Letters</w:t></w:r>
        <w:r><w:t>, 22, 10–19. https://doi.org/10.1016/j.onc.2021.01.005</w:t></w:r>
      </w:p>`,
    expectedItems: [
      { expectedRefId: 'a1111111-1111-4111-8111-111111111111', expectedStatus: 'AUTO_APPROVED' },
    ],
  },
  {
    id: 'DOCX-07B',
    description: 'Same-author/same-year collision WITHOUT References section triggers Profile B Uniqueness Gate -> AMBIGUOUS',
    bodyXml: `
      <w:p><w:r><w:t>Unresolved collision without bibliography (Adeyemi et al., 2021).</w:t></w:r></w:p>`,
    expectedItems: [
      { expectedRefId: 'a1111111-1111-4111-8111-111111111111', expectedStatus: 'AMBIGUOUS' },
    ],
  },
  {
    id: 'DOCX-08',
    description: 'Table cells extracted; equations and References section protected',
    bodyXml: `
      <w:tbl><w:tr><w:tc><w:p><w:r><w:t>Table evidence (O'Connor &amp; García-López, 2022).</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
      <w:p>
        <w:r><w:t xml:space="preserve">Model: </w:t></w:r>
        <m:oMath><m:r><m:t>(Smith, 2020)</m:t></m:r></m:oMath>
        <w:r><w:t xml:space="preserve"> holds here.</w:t></w:r>
      </w:p>
      <w:p><w:r><w:t>References</w:t></w:r></w:p>
      <w:p><w:r><w:t>O'Connor, M., &amp; García-López, E. (2022). Enzyme Kinetics in Hypoxic Microenvironments. FEBS Letters. https://doi.org/10.1000/oconnor.2022</w:t></w:r></w:p>`,
    expectedItems: [
      { expectedRefId: 'b2222222-2222-4222-8222-222222222222', expectedStatus: 'AUTO_APPROVED' },
    ],
  },
  {
    id: 'DOCX-10',
    description: 'Mixed plain-text citation alongside existing MENDELEY_CITATION_v3_ SDT and ADDIN Word field',
    bodyXml: `
      <w:p>
        <w:r><w:t xml:space="preserve">Smart </w:t></w:r>
        <w:sdt>
          <w:sdtPr><w:tag w:val="${mendeleyTagSample}"/></w:sdtPr>
          <w:sdtContent><w:r><w:t>(Hanahan &amp; Weinberg, 2011)</w:t></w:r></w:sdtContent>
        </w:sdt>
        <w:r><w:t xml:space="preserve"> and legacy </w:t></w:r>
        <w:r><w:fldChar w:fldCharType="begin"/></w:r>
        <w:r><w:instrText> ADDIN CSL_CITATION {} </w:instrText></w:r>
        <w:r><w:fldChar w:fldCharType="separate"/></w:r>
        <w:r><w:t>(Jumper et al., 2021)</w:t></w:r>
        <w:r><w:fldChar w:fldCharType="end"/></w:r>
        <w:r><w:t xml:space="preserve"> plus plain text (Smith, 2020).</w:t></w:r>
      </w:p>`,
    expectedItems: [
      { expectedRefId: 'd1111111-1111-4111-8111-111111111111', expectedStatus: 'AUTO_APPROVED' },
    ],
  },
];
