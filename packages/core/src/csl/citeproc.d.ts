declare module 'citeproc' {
  export interface CiteprocSys {
    retrieveLocale(lang: string): string;
    retrieveItem(id: string): Record<string, unknown>;
  }

  export interface CiteprocCitationItem {
    id: string;
    locator?: string;
    label?: string;
    prefix?: string;
    suffix?: string;
    'suppress-author'?: boolean;
    'author-only'?: boolean;
    composite?: boolean;
  }

  export interface CiteprocCitationCluster {
    citationID: string;
    properties: {
      noteIndex: number;
      mode?: 'composite' | 'suppress-author' | 'author-only' | string;
    };
    citationItems: CiteprocCitationItem[];
  }

  export type CiteprocRebuildEntry = [citationID: string, noteIndex: number, text: string];

  export interface CiteprocBibliographyMeta {
    maxoffset?: number;
    entryspacing?: number;
    linespacing?: number;
    hangingindent?: boolean;
    'second-field-align'?: string | false;
    bibstart?: string;
    bibend?: string;
    entry_ids?: string[][];
  }

  export type CiteprocBibliographyResult = [CiteprocBibliographyMeta, string[]] | false;

  export interface CiteprocEngine {
    opt: Record<string, unknown>;
    updateItems(ids: string[]): void;
    rebuildProcessorState(
      clusters: CiteprocCitationCluster[],
      mode?: 'html' | 'text' | 'rtf',
      uncited?: string[],
    ): CiteprocRebuildEntry[];
    processCitationCluster(
      citation: CiteprocCitationCluster,
      citationsPre: Array<[string, number]>,
      citationsPost: Array<[string, number]>,
      mode?: 'html' | 'text' | 'rtf',
    ): [{ bibchange: boolean; citation_errors?: unknown[] }, Array<[number, string, string]>];
    makeBibliography(): CiteprocBibliographyResult;
  }

  export interface CiteprocNamespace {
    Engine: new (
      sys: CiteprocSys,
      styleXml: string,
      lang?: string,
      forceLang?: boolean,
    ) => CiteprocEngine;
  }

  const citeproc: CiteprocNamespace;
  export const Engine: CiteprocNamespace['Engine'];
  export default citeproc;
}
