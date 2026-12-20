export interface MendeleyOAuthConfig {
  clientId: string;
  redirectUri: string;
  scope?: string;
  authorizeUrl?: string;
  tokenUrl?: string;
  /** Optional stateless CORS token-exchange proxy endpoint (SDD Section 9) */
  tokenProxyUrl?: string;
  /** Optional client secret (only for confidential clients / server-assisted proxy) */
  clientSecret?: string;
  fetchFn?: typeof fetch;
}

export interface PkceChallenge {
  codeVerifier: string;
  codeChallenge: string;
  codeChallengeMethod: 'S256';
  state: string;
}

export interface MendeleyTokenSet {
  accessToken: string;
  refreshToken?: string;
  tokenType: string;
  expiresIn: number;
  expiresAt: number;
  scope?: string;
}

export interface MendeleyTokenStore {
  getTokens(): MendeleyTokenSet | null;
  setTokens(tokens: MendeleyTokenSet): void;
  clear(): void;
}

/**
 * In-memory short-lived token store (never writes tokens to disk or logs).
 */
export class InMemoryMendeleyTokenStore implements MendeleyTokenStore {
  private current: MendeleyTokenSet | null = null;

  getTokens(): MendeleyTokenSet | null {
    return this.current;
  }

  setTokens(tokens: MendeleyTokenSet): void {
    this.current = { ...tokens };
  }

  clear(): void {
    this.current = null;
  }
}

export interface MendeleyApiPerson {
  first_name?: string;
  last_name: string;
}

export interface MendeleyApiIdentifiers {
  doi?: string;
  pmid?: string;
  pmcid?: string;
  issn?: string;
  isbn?: string;
  arxiv?: string;
  scopus?: string;
  [key: string]: string | undefined;
}

export interface MendeleyApiDocument {
  id: string;
  title?: string;
  type?: string;
  authors?: MendeleyApiPerson[];
  editors?: MendeleyApiPerson[];
  year?: number;
  month?: number;
  day?: number;
  source?: string;
  source_short?: string;
  volume?: string;
  issue?: string;
  pages?: string;
  publisher?: string;
  city?: string;
  edition?: string;
  abstract?: string;
  websites?: string[];
  identifiers?: MendeleyApiIdentifiers;
  group_id?: string;
  folder_uuids?: string[];
  trashed?: boolean;
  created?: string;
  last_modified?: string;
  [key: string]: unknown;
}

export interface MendeleyFolder {
  id: string;
  name: string;
  parent_id?: string;
  group_id?: string;
  created?: string;
  modified?: string;
}

export interface MendeleyGroup {
  id: string;
  name: string;
  description?: string;
  access_level?: string;
  role?: string;
}
