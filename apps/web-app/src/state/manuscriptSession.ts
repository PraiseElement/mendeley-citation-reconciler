import JSZip from 'jszip';
import {
  extractCitationsFromDocx,
  loadDocxManuscript,
  type CanonicalReference,
  type ManuscriptExtractionResult,
} from '@mcr/core';

export interface ManuscriptParagraphPreview {
  paragraphIndex: number;
  text: string;
  containerKind: 'body' | 'table-cell';
  isBibliography: boolean;
}

export interface WebManuscriptSession {
  fileName: string;
  byteLength: number;
  /** Defensively cloned immutable copy of the original uploaded .docx */
  originalBytes: Uint8Array;
  sha256: string;
  paragraphs: ManuscriptParagraphPreview[];
  extraction: ManuscriptExtractionResult;
}

/**
 * Browser-safe binary file reader with FileReader fallback for older runtimes/jsdom.
 */
export async function readBrowserFileBytes(file: Blob): Promise<Uint8Array> {
  if (typeof file.arrayBuffer === 'function') {
    const buffer = await file.arrayBuffer();
    return new Uint8Array(buffer);
  }
  return new Promise<Uint8Array>((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => {
      if (reader.result instanceof ArrayBuffer) {
        resolve(new Uint8Array(reader.result));
      } else {
        reject(new Error('Could not read file as binary buffer.'));
      }
    };
    reader.onerror = () => reject(reader.error ?? new Error('File read failed.'));
    reader.readAsArrayBuffer(file);
  });
}

/**
 * Browser-safe text file reader with FileReader fallback.
 */
export async function readBrowserFileText(file: Blob): Promise<string> {
  if (typeof file.text === 'function') {
    return file.text();
  }
  return new Promise<string>((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => {
      if (typeof reader.result === 'string') {
        resolve(reader.result);
      } else {
        reject(new Error('Could not read file as UTF-8 text.'));
      }
    };
    reader.onerror = () => reject(reader.error ?? new Error('Text file read failed.'));
    reader.readAsText(file, 'utf-8');
  });
}

/**
 * Load a `.docx` manuscript entirely client-side and build an immutable session snapshot.
 */
export async function loadWebManuscriptSession(
  bytes: Uint8Array,
  fileName: string,
): Promise<WebManuscriptSession> {
  const immutableCopy = new Uint8Array(bytes);
  const manuscript = await loadDocxManuscript(immutableCopy);
  const extraction = extractCitationsFromDocx(manuscript);
  const bibSet = new Set(extraction.protectedBibliographyParagraphIndices);

  const paragraphs: ManuscriptParagraphPreview[] = manuscript.paragraphs.map((p) => ({
    paragraphIndex: p.paragraphIndex,
    text: p.fullText,
    containerKind: p.containerKind,
    isBibliography: bibSet.has(p.paragraphIndex) || p.isInsideSmartBibliographySdt,
  }));

  return {
    fileName,
    byteLength: immutableCopy.byteLength,
    originalBytes: immutableCopy,
    sha256: extraction.sha256,
    paragraphs,
    extraction,
  };
}

/**
 * Generate a realistic sample `.docx` manuscript in memory for interactive browser trials.
 * Includes parenthetical + page locator, narrative, colliding repeated citations, a table-cell
 * citation, and an italicized plain-text References section.
 */
export async function createSampleWebManuscriptDocx(): Promise<Uint8Array> {
  const zip = new JSZip();
  const fixedDate = new Date('2026-01-01T00:00:00Z');
  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>`,
    { date: fixedDate, createFolders: false },
  );
  zip.file(
    '_rels/.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`,
    { date: fixedDate, createFolders: false },
  );
  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:r><w:t>Translational Oncology &amp; Computational Docking Review (Demo)</w:t></w:r></w:p>
    <w:p><w:r><w:t>The hallmarks of cancer framework organizes tumor biology into core capabilities (Hanahan &amp; Weinberg, 2011, p. 648).</w:t></w:r></w:p>
    <w:p><w:r><w:t>Jumper et al. (2021) demonstrated highly accurate protein structure prediction at atomic resolution.</w:t></w:r></w:p>
    <w:p><w:r><w:t>Clinical cohort disparities were reported across urban screening programs (Adeyemi et al., 2021).</w:t></w:r></w:p>
    <w:p><w:r><w:t>Follow-up modeling confirmed the same screening trend across regional sites (Adeyemi et al., 2021).</w:t></w:r></w:p>
    <w:p><w:r><w:t>Metabolic reprogramming fuels rapid cellular proliferation (Vander Heiden et al., 2009).</w:t></w:r></w:p>
    <w:tbl>
      <w:tr>
        <w:tc><w:p><w:r><w:t>Docking Engine</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>AutoDock Vina benchmark (Trott &amp; Olson, 2010)</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
    <w:p><w:r><w:t>References</w:t></w:r></w:p>
    <w:p><w:r><w:t>Hanahan, D., &amp; Weinberg, R. A. (2011). Hallmarks of Cancer: The Next Generation. </w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t>Cell</w:t></w:r><w:r><w:t>, 144(5), 646-674. https://doi.org/10.1016/j.cell.2011.02.013</w:t></w:r></w:p>
    <w:p><w:r><w:t>Jumper, J., et al. (2021). Highly accurate protein structure prediction with AlphaFold. </w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t>Nature</w:t></w:r><w:r><w:t>, 596, 583-589. https://doi.org/10.1038/s41586-021-03819-2</w:t></w:r></w:p>
    <w:p><w:r><w:t>Trott, O., &amp; Olson, A. J. (2010). AutoDock Vina: Improving the speed and accuracy of docking with a new scoring function, efficient optimization, and multithreading. </w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t>Journal of Computational Chemistry</w:t></w:r><w:r><w:t>, 31(2), 455-461. https://doi.org/10.1002/jcc.21334</w:t></w:r></w:p>
    <w:p><w:r><w:t>Vander Heiden, M. G., Cantley, L. C., &amp; Thompson, C. B. (2009). Understanding the Warburg Effect: The Metabolic Requirements of Cell Proliferation. </w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t>Science</w:t></w:r><w:r><w:t>, 324(5930), 1029-1033. https://doi.org/10.1126/science.1160809</w:t></w:r></w:p>
  </w:body>
</w:document>`,
    { date: fixedDate, createFolders: false },
  );
  return zip.generateAsync({ type: 'uint8array' });
}

/**
 * Sample Mendeley-UUID-backed reference library paired with `createSampleWebManuscriptDocx`.
 * Includes two colliding 2021 Adeyemi et al. references to demonstrate human disambiguation.
 */
export function createSampleWebLibrary(): CanonicalReference[] {
  return [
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
          { family: 'Hanahan', given: 'Douglas' },
          { family: 'Weinberg', given: 'Robert A.' },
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
          { family: 'Cantley', given: 'Lewis C.' },
          { family: 'Thompson', given: 'Craig B.' },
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
          { family: 'Jumper', given: 'John' },
          { family: 'Evans', given: 'Richard' },
          { family: 'Žídek', given: 'Augustin' },
          { family: 'Hassabis', given: 'Demis' },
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
          { family: 'Trott', given: 'Oleg' },
          { family: 'Olson', given: 'Arthur J.' },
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
          { family: 'Adeyemi', given: 'Kemi' },
          { family: 'Mensah', given: 'Peter' },
          { family: 'Okafor', given: 'Tunde' },
        ],
        'container-title': 'Oncology Letters',
        issued: { 'date-parts': [[2021]] },
        volume: '21',
        page: '112-120',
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
          { family: 'Adeyemi', given: 'Kemi' },
          { family: 'Bello', given: 'Sadiq' },
          { family: 'Dada', given: 'Rukayat' },
        ],
        'container-title': 'Global Cardiology Reports',
        issued: { 'date-parts': [[2021]] },
        volume: '8',
        page: '44-59',
        DOI: '10.1016/j.cardio.2021.04.012',
      },
    },
  ];
}
