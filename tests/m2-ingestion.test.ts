import { readFile } from 'node:fs/promises';
import { resolve } from 'node:path';
import { describe, expect, it } from 'vitest';
import {
  buildMendeleyAuthUrl,
  computePkceCodeChallenge,
  decodeMendeleyCitationTag,
  encodeMendeleyCitationTag,
  exchangeAuthorizationCode,
  generatePkcePair,
  getReferenceFullSurname,
  getReferenceYear,
  importReferencesFromText,
  InMemoryMendeleyTokenStore,
  mapMendeleyDocumentToCanonical,
  MendeleyApiClient,
  MendeleyOAuthError,
  normalizeDoi,
  parseBibtex,
  parseNextLinkHeader,
  parseRis,
  refreshAccessToken,
  type MendeleyApiDocument,
} from '../packages/core/src/index.js';
import { inspectDocxBuffer } from '../scripts/inspect-mendeley.js';

describe('Milestone 1 Gate Verification: Real Mendeley Cite v3 DOCX Fixtures', () => {
  it('decodes all 4 MENDELEY_CITATION_v3_ tags with identical UUIDs across APA and Vancouver fixtures', async () => {
    const apaBytes = await readFile(resolve('tests/fixtures/mendeley-apa.docx'));
    const vanBytes = await readFile(resolve('tests/fixtures/mendeley-vancouver-ama.docx'));

    const [apaReport, vanReport] = await Promise.all([
      inspectDocxBuffer(apaBytes, 'mendeley-apa.docx'),
      inspectDocxBuffer(vanBytes, 'mendeley-vancouver-ama.docx'),
    ]);

    const apaCiteSdts = apaReport.sdts.filter((s) => s.tag?.startsWith('MENDELEY_CITATION_v3_'));
    const vanCiteSdts = vanReport.sdts.filter((s) => s.tag?.startsWith('MENDELEY_CITATION_v3_'));

    expect(apaCiteSdts).toHaveLength(4);
    expect(vanCiteSdts).toHaveLength(4);

    const apaUuids = new Set<string>();
    const vanUuids = new Set<string>();

    for (const sdt of apaCiteSdts) {
      const decoded = decodeMendeleyCitationTag(sdt.tag!);
      expect(decoded).not.toBeNull();
      for (const item of decoded!.citationItems) {
        apaUuids.add(item.id);
      }

      // Round-trip re-encode and decode
      const reencoded = encodeMendeleyCitationTag(decoded!);
      expect(decodeMendeleyCitationTag(reencoded)).toEqual(decoded);
    }

    for (const sdt of vanCiteSdts) {
      const decoded = decodeMendeleyCitationTag(sdt.tag!);
      expect(decoded).not.toBeNull();
      for (const item of decoded!.citationItems) {
        vanUuids.add(item.id);
      }
    }

    expect(Array.from(apaUuids).sort()).toEqual([
      '1c7866b7-ee52-3182-b47f-0fadd72aaf14',
      '63c23052-51f8-3cb7-8ecf-55cba08f1146',
      '66a50997-89be-33fb-a9d7-8c20716704b8',
      'e94fa8d4-7e04-389a-8e70-9c8787f0ab9c',
    ]);
    expect(Array.from(vanUuids).sort()).toEqual(Array.from(apaUuids).sort());

    // Verify composite (narrative) and locator citations decoded accurately
    const narrativePayload = decodeMendeleyCitationTag(apaCiteSdts[2]!.tag!);
    expect(narrativePayload?.properties.mode).toBe('composite');
    expect(narrativePayload?.citationItems[0]?.composite).toBe(true);

    const locatorPayload = decodeMendeleyCitationTag(apaCiteSdts[3]!.tag!);
    expect(locatorPayload?.citationItems[0]?.label).toBe('page');
    expect(locatorPayload?.citationItems[0]?.locator).toBe('455');
  });
});

describe('Milestone 2: Mendeley OAuth 2.0 + PKCE', () => {
  it('matches RFC 7636 Appendix B S256 code_challenge test vector', async () => {
    const verifier = 'dBjftJeZ4CVP-mB92K27uhbUJU1p1r_wW1gFWFOEjXk';
    const challenge = await computePkceCodeChallenge(verifier);
    expect(challenge).toBe('E9Melhoa2OwvFrEMTJguCHaoeK1t8URWbuGJSstw-cM');
  });

  it('generates PKCE pair, builds auth URL, exchanges code, refreshes tokens, and rejects state mismatch', async () => {
    const pkce = await generatePkcePair();
    expect(pkce.codeVerifier.length).toBeGreaterThanOrEqual(43);
    expect(pkce.codeChallengeMethod).toBe('S256');
    expect(pkce.state.length).toBeGreaterThan(10);

    const authUrl = buildMendeleyAuthUrl(
      { clientId: 'mcr-client-123', redirectUri: 'https://mcr.local/callback' },
      pkce,
    );
    const parsedUrl = new URL(authUrl);
    expect(parsedUrl.origin + parsedUrl.pathname).toBe('https://api.mendeley.com/oauth/authorize');
    expect(parsedUrl.searchParams.get('response_type')).toBe('code');
    expect(parsedUrl.searchParams.get('code_challenge')).toBe(pkce.codeChallenge);
    expect(parsedUrl.searchParams.get('code_challenge_method')).toBe('S256');
    expect(parsedUrl.searchParams.get('state')).toBe(pkce.state);

    let capturedEndpoint = '';
    let capturedBody = '';
    const mockFetch: typeof fetch = async (input, init) => {
      capturedEndpoint = String(input);
      capturedBody = String(init?.body ?? '');
      return new Response(
        JSON.stringify({
          access_token: 'access-abc',
          refresh_token: 'refresh-xyz',
          token_type: 'bearer',
          expires_in: 3600,
          scope: 'all',
        }),
        { status: 200, headers: { 'Content-Type': 'application/json' } },
      );
    };

    const config = {
      clientId: 'mcr-client-123',
      redirectUri: 'https://mcr.local/callback',
      tokenProxyUrl: 'https://proxy.mcr.local/oauth/token',
      fetchFn: mockFetch,
    };

    await expect(
      exchangeAuthorizationCode(config, {
        code: 'auth-code-1',
        codeVerifier: pkce.codeVerifier,
        expectedState: pkce.state,
        returnedState: 'wrong-state',
      }),
    ).rejects.toThrow(MendeleyOAuthError);

    const tokens = await exchangeAuthorizationCode(config, {
      code: 'auth-code-1',
      codeVerifier: pkce.codeVerifier,
      expectedState: pkce.state,
      returnedState: pkce.state,
    });
    expect(capturedEndpoint).toBe('https://proxy.mcr.local/oauth/token');
    expect(capturedBody).toContain('grant_type=authorization_code');
    expect(capturedBody).toContain(`code_verifier=${encodeURIComponent(pkce.codeVerifier)}`);
    expect(tokens.accessToken).toBe('access-abc');
    expect(tokens.refreshToken).toBe('refresh-xyz');

    const store = new InMemoryMendeleyTokenStore();
    store.setTokens(tokens);
    expect(store.getTokens()?.accessToken).toBe('access-abc');

    const refreshed = await refreshAccessToken(config, 'refresh-xyz');
    expect(capturedBody).toContain('grant_type=refresh_token');
    expect(refreshed.accessToken).toBe('access-abc');
    store.clear();
    expect(store.getTokens()).toBeNull();
  });
});

describe('Milestone 2: Mendeley REST Client & CSL-JSON Mapper', () => {
  it('parses RFC 5988 rel="next" Link headers', () => {
    expect(
      parseNextLinkHeader(
        '<https://api.mendeley.com/documents?limit=200&marker=abc>; rel="next", <https://api.mendeley.com/documents?limit=200>; rel="last"',
      ),
    ).toBe('https://api.mendeley.com/documents?limit=200&marker=abc');
    expect(parseNextLinkHeader('<https://api.mendeley.com/documents>; rel="last"')).toBeNull();
    expect(parseNextLinkHeader(null)).toBeNull();
  });

  it('normalizes Mendeley API documents into CSL-JSON matching Mendeley Cite itemData', () => {
    const raw: MendeleyApiDocument = {
      id: '66a50997-89be-33fb-a9d7-8c20716704b8',
      type: 'journal',
      title: 'Understanding the Warburg Effect: The Metabolic Requirements of Cell Proliferation',
      authors: [
        { first_name: 'Matthew G.', last_name: 'Vander Heiden' },
        { first_name: 'Lewis C.', last_name: 'Cantley' },
        { first_name: 'Craig B.', last_name: 'Thompson' },
      ],
      year: 2009,
      month: 5,
      day: 22,
      source: 'Science',
      source_short: 'Science (1979).',
      volume: '324',
      issue: '5930',
      pages: '1029-1033',
      identifiers: {
        doi: 'https://doi.org/10.1126/science.1160809',
        pmid: 'PMID: 19460998',
        issn: '0036-8075',
      },
    };

    const ref = mapMendeleyDocumentToCanonical(raw);
    expect(ref.mendeley_uuid).toBe('66a50997-89be-33fb-a9d7-8c20716704b8');
    expect(ref.csl.id).toBe('66a50997-89be-33fb-a9d7-8c20716704b8');
    expect(ref.csl.type).toBe('article-journal');
    expect(ref.doi).toBe('10.1126/science.1160809');
    expect(ref.csl.DOI).toBe('10.1126/science.1160809');
    expect(ref.pmid).toBe('19460998');
    expect(ref.csl.issued?.['date-parts']).toEqual([[2009, 5, 22]]);
    expect(ref.csl.author?.[0]?.['non-dropping-particle']).toBe('Vander');
    expect(ref.csl.author?.[0]?.family).toBe('Heiden');
    expect(getReferenceFullSurname(ref.csl.author![0]!)).toBe('Vander Heiden');
    expect(getReferenceYear(ref.csl)).toBe(2009);
  });

  it('lists folders, groups, and paginated documents filtered by folderId and excluding trashed', async () => {
    const requestedUrls: string[] = [];
    const mockFetch: typeof fetch = async (input, init) => {
      expect(init?.method).toBe('GET');
      const url = String(input);
      requestedUrls.push(url);

      if (url.includes('/folders/folder-1/documents')) {
        return new Response(
          JSON.stringify([
            { id: '1c7866b7-ee52-3182-b47f-0fadd72aaf14' },
            { id: 'e94fa8d4-7e04-389a-8e70-9c8787f0ab9c' },
          ]),
          { status: 200 },
        );
      }
      if (url.includes('/folders?')) {
        return new Response(
          JSON.stringify([{ id: 'folder-1', name: 'Oncology Review' }]),
          { status: 200 },
        );
      }
      if (url.includes('/groups?')) {
        return new Response(
          JSON.stringify([{ id: 'group-1', name: 'Lab Shared', access_level: 'private' }]),
          { status: 200 },
        );
      }
      if (url.includes('marker=page2')) {
        return new Response(
          JSON.stringify([
            {
              id: '66a50997-89be-33fb-a9d7-8c20716704b8',
              type: 'journal',
              title: 'Warburg Effect',
              year: 2009,
            },
            {
              id: 'deadbeef-0000-0000-0000-000000000000',
              type: 'journal',
              title: 'Trashed Paper',
              trashed: true,
            },
          ]),
          { status: 200 },
        );
      }
      if (url.includes('/documents/e94fa8d4-7e04-389a-8e70-9c8787f0ab9c')) {
        return new Response(
          JSON.stringify({
            id: 'e94fa8d4-7e04-389a-8e70-9c8787f0ab9c',
            type: 'journal',
            title: 'AutoDock Vina',
            authors: [{ first_name: 'Oleg', last_name: 'Trott' }],
            year: 2010,
            identifiers: { doi: '10.1002/jcc.21334' },
          }),
          { status: 200 },
        );
      }
      if (url.includes('/documents?')) {
        return new Response(
          JSON.stringify([
            {
              id: '1c7866b7-ee52-3182-b47f-0fadd72aaf14',
              type: 'journal',
              title: 'Hallmarks of Cancer: The Next Generation',
              authors: [{ first_name: 'Douglas', last_name: 'Hanahan' }],
              year: 2011,
              identifiers: { doi: '10.1016/j.cell.2011.02.013' },
            },
          ]),
          {
            status: 200,
            headers: {
              Link: '<https://api.mendeley.com/documents?view=all&limit=200&marker=page2>; rel="next"',
            },
          },
        );
      }
      return new Response('Not Found', { status: 404 });
    };

    const client = new MendeleyApiClient({
      accessToken: 'token-123',
      fetchFn: mockFetch,
    });

    const folders = await client.listFolders();
    const groups = await client.listGroups();
    expect(folders[0]?.name).toBe('Oncology Review');
    expect(groups[0]?.name).toBe('Lab Shared');

    const allDocs = await client.listDocuments();
    expect(allDocs).toHaveLength(2); // trashed excluded

    const folderDocs = await client.listDocuments({ folderId: 'folder-1' });
    expect(folderDocs.map((d) => d.mendeley_uuid)).toEqual([
      '1c7866b7-ee52-3182-b47f-0fadd72aaf14',
      'e94fa8d4-7e04-389a-8e70-9c8787f0ab9c',
    ]);
    expect(folderDocs[0]?.folder_ids).toContain('folder-1');
    expect(requestedUrls.some((u) => u.includes('marker=page2'))).toBe(true);
  });
});

describe('Milestone 2: Offline RIS & BibTeX Importers', () => {
  it('parses RIS records with multi-line abstracts, SP/EP pages, and DOI normalization', () => {
    const risInput = `\uFEFFTY  - JOUR
ID  - ref-hanahan-2011
AU  - Hanahan, Douglas
AU  - Weinberg, Robert A.
TI  - Hallmarks of Cancer: The Next Generation
JO  - Cell
PY  - 2011/03//
VL  - 144
IS  - 5
SP  - 646
EP  - 674
SN  - 0092-8674
DO  - https://doi.org/10.1016/j.cell.2011.02.013
AB  - The hallmarks of cancer comprise biological capabilities
  acquired during multistep tumorigenesis.
ER  - 

TY  - CHAP
AU  - Vander Heiden, Matthew G.
ED  - Alberts, Bruce
TI  - Tumor Metabolism Chapter
BT  - Molecular Biology of Cancer
PY  - 2018
PB  - Garland Science
CY  - New York
SP  - 101
EP  - 130
SN  - 9780815344322
ER  - 
`;

    const refs = importReferencesFromText(risInput, 'auto');
    expect(refs).toHaveLength(2);

    const first = refs[0]!;
    expect(first.source_kind).toBe('ris');
    expect(first.mendeley_uuid).toBeNull();
    expect(first.source_record_key).toBe('ref-hanahan-2011');
    expect(first.doi).toBe('10.1016/j.cell.2011.02.013');
    expect(first.csl.type).toBe('article-journal');
    expect(first.csl.page).toBe('646-674');
    expect(first.csl.ISSN).toBe('0092-8674');
    expect(first.csl.issued?.['date-parts']).toEqual([[2011, 3]]);
    expect(first.csl.abstract).toContain('acquired during multistep tumorigenesis.');

    const second = refs[1]!;
    expect(second.csl.type).toBe('chapter');
    expect(second.csl.author?.[0]?.['non-dropping-particle']).toBe('Vander');
    expect(second.csl.author?.[0]?.family).toBe('Heiden');
    expect(second.csl.ISBN).toBe('9780815344322');
    expect(second.csl['publisher-place']).toBe('New York');
  });

  it('parses BibTeX records with LaTeX diacritics, @string macros, institutional authors, and month names', () => {
    const bibInput = `@string{nat = "Nature"}

@article{Jumper2021,
  author = {Jumper, John and {\\v{Z}}{\\'{\\i}}dek, Augustin and Hassabis, Demis},
  title = {Highly accurate protein structure prediction with {AlphaFold}},
  journal = nat,
  year = {2021},
  month = aug,
  volume = {596},
  number = {7873},
  pages = {583--589},
  doi = {10.1038/s41586-021-03819-2},
  pmid = {34265844}
}

@techreport{WHO2022,
  author = {{World Health Organization}},
  title = {Global Cancer Report},
  institution = {WHO Press},
  year = 2022,
  month = mar,
  url = {https://who.int/report}
}
`;

    const refs = importReferencesFromText(bibInput, 'auto');
    expect(refs).toHaveLength(2);

    const jumper = refs[0]!;
    expect(jumper.source_kind).toBe('bibtex');
    expect(jumper.mendeley_uuid).toBeNull();
    expect(jumper.source_record_key).toBe('Jumper2021');
    expect(jumper.csl.title).toBe('Highly accurate protein structure prediction with AlphaFold');
    expect(jumper.csl['container-title']).toBe('Nature');
    expect(jumper.csl.author?.[1]?.family).toBe('Žídek');
    expect(jumper.csl.author?.[1]?.given).toBe('Augustin');
    expect(jumper.csl.issued?.['date-parts']).toEqual([[2021, 8]]);
    expect(jumper.csl.page).toBe('583-589');
    expect(jumper.doi).toBe('10.1038/s41586-021-03819-2');
    expect(jumper.pmid).toBe('34265844');

    const who = refs[1]!;
    expect(who.csl.type).toBe('report');
    expect(who.csl.author?.[0]).toEqual({ literal: 'World Health Organization' });
    expect(who.csl.issued?.['date-parts']).toEqual([[2022, 3]]);
  });

  it('normalizes DOI prefixes and rejects invalid DOIs', () => {
    expect(normalizeDoi('https://dx.doi.org/10.1002/jcc.21334.')).toEqual({
      canonical: '10.1002/jcc.21334',
      lowercase: '10.1002/jcc.21334',
    });
    expect(normalizeDoi('doi: 10.1016/J.CELL.2011.02.013')).toEqual({
      canonical: '10.1016/J.CELL.2011.02.013',
      lowercase: '10.1016/j.cell.2011.02.013',
    });
    expect(normalizeDoi('not-a-doi')).toBeNull();
  });

  it('supports direct parseRis and parseBibtex entrypoints', () => {
    expect(parseRis('')).toEqual([]);
    expect(parseBibtex('')).toEqual([]);
  });
});
