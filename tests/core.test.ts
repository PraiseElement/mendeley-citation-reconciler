import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { diffDocxBuffers, formatDiffReport } from '../scripts/diff-docx.js';
import { formatInspectionReport, inspectDocxBuffer } from '../scripts/inspect-mendeley.js';

function encodeUtf16LeWithBom(str: string): Uint8Array {
  const buf = Buffer.from(`\uFEFF${str}`, 'utf16le');
  return new Uint8Array(buf.buffer, buf.byteOffset, buf.byteLength);
}

async function buildSyntheticDocx(options: {
  citationText: string;
  styleId: string;
  mendeleyUuid: string;
}): Promise<Uint8Array> {
  const zip = new JSZip();

  const tagJson = JSON.stringify({
    citationID: 'cit-001',
    citationItems: [{ id: options.mendeleyUuid }],
  });

  const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p>
      <w:r><w:t xml:space="preserve">Prior research </w:t></w:r>
      <w:sdt>
        <w:sdtPr>
          <w:id w:val="123456789"/>
          <w:alias w:val="Mendeley Citation"/>
          <w:tag w:val="${tagJson.replace(/"/g, '&quot;')}"/>
        </w:sdtPr>
        <w:sdtContent>
          <w:r><w:t>${options.citationText}</w:t></w:r>
        </w:sdtContent>
      </w:sdt>
      <w:r><w:t xml:space="preserve"> supports this claim.</w:t></w:r>
    </w:p>
    <w:p>
      <w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>
    </w:p>
    <w:p>
      <w:r><w:fldChar w:fldCharType="begin"/></w:r>
      <w:r><w:instrText xml:space="preserve"> ADDIN CSL_CITATION {"schema":"https://example.org/csl","id":"${options.mendeleyUuid}"} </w:instrText></w:r>
      <w:r><w:fldChar w:fldCharType="separate"/></w:r>
      <w:r><w:t>(Complex Field Text)</w:t></w:r>
      <w:r><w:fldChar w:fldCharType="end"/></w:r>
    </w:p>
  </w:body>
</w:document>`;

  const customXml = `<?xml version="1.0" encoding="UTF-16"?>
<mendeleyCite xmlns="urn:mendeley:cite:test">
  <styleId>${options.styleId}</styleId>
  <cslJson>{"id":"${options.mendeleyUuid}","type":"article-journal","title":"Sample Study"}</cslJson>
</mendeleyCite>`;

  const itemPropsXml = `<?xml version="1.0" encoding="UTF-8" standalone="no"?>
<ds:datastoreItem ds:itemID="{AAAAAAAA-BBBB-CCCC-DDDD-EEEEEEEEEEEE}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml">
  <ds:schemaRefs>
    <ds:schemaRef ds:uri="urn:mendeley:cite:test"/>
  </ds:schemaRefs>
</ds:datastoreItem>`;

  const relsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`;

  const docRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml" Target="../customXml/item1.xml"/>
</Relationships>`;

  const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
</w:styles>`;

  zip.file('_rels/.rels', relsXml);
  zip.file('word/document.xml', documentXml);
  zip.file('word/_rels/document.xml.rels', docRelsXml);
  zip.file('word/styles.xml', stylesXml);
  zip.file('customXml/item1.xml', encodeUtf16LeWithBom(customXml));
  zip.file('customXml/itemProps1.xml', itemPropsXml);

  return zip.generateAsync({ type: 'uint8array' });
}

describe('Milestone 1: inspect-mendeley and diff-docx', () => {
  const sampleUuid = '550e8400-e29b-41d4-a716-446655440000';

  it('extracts SDTs, simple/complex fields, rels, and UTF-16LE customXml without null-byte corruption', async () => {
    const docx = await buildSyntheticDocx({
      citationText: '(Smith et al., 2020)',
      styleId: 'apa',
      mendeleyUuid: sampleUuid,
    });

    const report = await inspectDocxBuffer(docx, 'sample-apa.docx');

    // Manifest categories
    const docEntry = report.manifest.find((m) => m.path === 'word/document.xml');
    const customEntry = report.manifest.find((m) => m.path === 'customXml/item1.xml');
    const relsEntry = report.manifest.find((m) => m.path === 'word/_rels/document.xml.rels');
    expect(docEntry?.category).toBe('DOCUMENT');
    expect(customEntry?.category).toBe('CUSTOM_XML');
    expect(customEntry?.encoding).toBe('utf-16le');
    expect(relsEntry?.category).toBe('RELS');

    // Highlighted rels
    expect(report.highlightedRels.some((r) => r.target.includes('customXml/item1.xml'))).toBe(true);

    // Content Control (<w:sdt>)
    expect(report.sdts).toHaveLength(1);
    const sdt = report.sdts[0]!;
    expect(sdt.id).toBe('123456789');
    expect(sdt.alias).toBe('Mendeley Citation');
    expect(sdt.innerText).toBe('(Smith et al., 2020)');
    expect(sdt.payloads.uuids).toContain(sampleUuid);
    expect(sdt.rawXml).toContain('<w:sdt>');

    // Fields (<w:fldSimple> and <w:fldChar>)
    expect(report.fields).toHaveLength(2);
    const simpleField = report.fields.find((f) => f.kind === 'fldSimple');
    const complexField = report.fields.find((f) => f.kind === 'fldChar');
    expect(simpleField?.instr).toContain('PAGE');
    expect(simpleField?.innerText).toBe('1');
    expect(complexField?.instr).toContain('ADDIN CSL_CITATION');
    expect(complexField?.innerText).toBe('(Complex Field Text)');
    expect(complexField?.payloads.uuids).toContain(sampleUuid);

    // CustomXML decoded cleanly
    const item1 = report.customXmlParts.find((c) => c.path === 'customXml/item1.xml');
    expect(item1).toBeDefined();
    expect(item1?.encoding).toBe('utf-16le');
    expect(item1?.decodedXml).not.toContain('\u0000');
    expect(item1?.decodedXml).toContain('<styleId>apa</styleId>');
    expect(item1?.payloads.uuids).toContain(sampleUuid);
    expect(item1?.payloads.decodedBlobs.some((b) => b.encoding === 'json')).toBe(true);

    const textReport = formatInspectionReport(report);
    expect(textReport).toContain('ZIP PACKAGE MANIFEST');
    expect(textReport).toContain('(Smith et al., 2020)');
  });

  it('diffs before and after style switch and omits unchanged XML parts', async () => {
    const beforeDocx = await buildSyntheticDocx({
      citationText: '(Smith et al., 2020)',
      styleId: 'apa',
      mendeleyUuid: sampleUuid,
    });
    const afterDocx = await buildSyntheticDocx({
      citationText: '[1]',
      styleId: 'vancouver',
      mendeleyUuid: sampleUuid,
    });

    const diff = await diffDocxBuffers(
      beforeDocx,
      afterDocx,
      'mendeley-apa.docx',
      'mendeley-vancouver.docx',
    );

    expect(diff.unchangedParts).toContain('word/styles.xml');
    expect(diff.modifiedParts).toEqual(['customXml/item1.xml', 'word/document.xml']);
    expect(diff.xmlDiffs.map((d) => d.path)).not.toContain('word/styles.xml');

    const docDiff = diff.xmlDiffs.find((d) => d.path === 'word/document.xml');
    const customDiff = diff.xmlDiffs.find((d) => d.path === 'customXml/item1.xml');
    expect(docDiff?.unifiedDiff).toContain('<w:t>(Smith et al., 2020)</w:t>');
    expect(docDiff?.unifiedDiff).toContain('<w:t>[1]</w:t>');
    expect(customDiff?.unifiedDiff).toContain('-  <styleId>apa</styleId>');
    expect(customDiff?.unifiedDiff).toContain('+  <styleId>vancouver</styleId>');

    expect(diff.sdtChanges).toHaveLength(1);
    expect(diff.sdtChanges[0]?.beforeText).toBe('(Smith et al., 2020)');
    expect(diff.sdtChanges[0]?.afterText).toBe('[1]');

    const formatted = formatDiffReport(diff);
    expect(formatted).toContain('MODIFIED');
    expect(formatted).toContain('Unchanged: 4 part(s) [omitted]');
  });
});
