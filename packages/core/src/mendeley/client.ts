import type { CanonicalReference } from '../schema/index.js';
import { mapMendeleyDocumentToCanonical } from './mapper.js';
import type { MendeleyApiDocument, MendeleyFolder, MendeleyGroup } from './types.js';

export const DEFAULT_MENDELEY_API_BASE_URL = 'https://api.mendeley.com';

export class MendeleyApiError extends Error {
  readonly status: number;

  constructor(message: string, status: number) {
    super(message);
    this.name = 'MendeleyApiError';
    this.status = status;
  }
}

export interface MendeleyApiClientOptions {
  accessToken: string | (() => Promise<string> | string);
  baseUrl?: string;
  fetchFn?: typeof fetch;
  pageLimit?: number;
}

/**
 * Parse RFC 5988 HTTP `Link` header and return the `rel="next"` URL if present.
 */
export function parseNextLinkHeader(linkHeader: string | null): string | null {
  if (!linkHeader) return null;
  const entries = linkHeader.split(/,(?=\s*<)/);
  for (const entry of entries) {
    const match = entry.trim().match(/^<([^>]+)>\s*;(.*)$/);
    if (!match?.[1] || !match[2]) continue;
    const params = match[2];
    if (/\brel\s*=\s*(?:"[^"]*\bnext\b[^"]*"|'[^']*\bnext\b[^']*'|next\b)/i.test(params)) {
      return match[1];
    }
  }
  return null;
}

/**
 * Strictly read-only Mendeley REST API client for listing Collections (`/folders`),
 * Private Groups (`/groups`), and library/group Documents (`/documents`).
 */
export class MendeleyApiClient {
  private readonly getToken: () => Promise<string> | string;
  private readonly baseUrl: string;
  private readonly fetchFn: typeof fetch;
  private readonly pageLimit: number;

  constructor(options: MendeleyApiClientOptions) {
    this.getToken =
      typeof options.accessToken === 'function'
        ? options.accessToken
        : () => options.accessToken as string;
    this.baseUrl = (options.baseUrl ?? DEFAULT_MENDELEY_API_BASE_URL).replace(/\/+$/, '');
    const resolvedFetch = options.fetchFn ?? globalThis.fetch;
    if (!resolvedFetch) {
      throw new Error('Global fetch API is unavailable for MendeleyApiClient.');
    }
    this.fetchFn = resolvedFetch;
    this.pageLimit = options.pageLimit ?? 200;
  }

  private async getJson<T>(url: string, acceptHeader: string): Promise<{ data: T; nextUrl: string | null }> {
    const token = await this.getToken();
    const response = await this.fetchFn(url, {
      method: 'GET',
      headers: {
        Authorization: `Bearer ${token}`,
        Accept: acceptHeader,
      },
    });

    if (!response.ok) {
      throw new MendeleyApiError(
        `Mendeley API GET ${url} failed with HTTP ${response.status}`,
        response.status,
      );
    }

    const data = (await response.json()) as T;
    const nextUrl = parseNextLinkHeader(response.headers.get('Link'));
    return { data, nextUrl };
  }

  private async getPaginated<T>(initialUrl: string, acceptHeader: string): Promise<T[]> {
    const collected: T[] = [];
    let nextUrl: string | null = initialUrl;
    const visited = new Set<string>();

    while (nextUrl) {
      if (visited.has(nextUrl)) {
        break;
      }
      visited.add(nextUrl);
      const page: { data: T[]; nextUrl: string | null } = await this.getJson<T[]>(
        nextUrl,
        acceptHeader,
      );
      if (Array.isArray(page.data)) {
        collected.push(...page.data);
      }
      nextUrl = page.nextUrl;
    }

    return collected;
  }

  /**
   * List Mendeley Collections (`/folders`), optionally scoped to a group.
   */
  async listFolders(options?: { groupId?: string }): Promise<MendeleyFolder[]> {
    const url = new URL(`${this.baseUrl}/folders`);
    url.searchParams.set('limit', String(this.pageLimit));
    if (options?.groupId) {
      url.searchParams.set('group_id', options.groupId);
    }
    return this.getPaginated<MendeleyFolder>(
      url.toString(),
      'application/vnd.mendeley-folder.1+json',
    );
  }

  /**
   * List Mendeley Private/Public Groups (`/groups`).
   */
  async listGroups(): Promise<MendeleyGroup[]> {
    const url = new URL(`${this.baseUrl}/groups`);
    url.searchParams.set('limit', String(this.pageLimit));
    return this.getPaginated<MendeleyGroup>(
      url.toString(),
      'application/vnd.mendeley-group.1+json',
    );
  }

  /**
   * List document UUIDs belonging to a specific Mendeley Collection (`/folders/{id}/documents`).
   */
  async listFolderDocumentIds(folderId: string, options?: { groupId?: string }): Promise<string[]> {
    const url = new URL(`${this.baseUrl}/folders/${encodeURIComponent(folderId)}/documents`);
    url.searchParams.set('limit', String(this.pageLimit));
    if (options?.groupId) {
      url.searchParams.set('group_id', options.groupId);
    }
    const items = await this.getPaginated<{ id: string }>(
      url.toString(),
      'application/vnd.mendeley-document.1+json',
    );
    return items.map((item) => item.id).filter(Boolean);
  }

  /**
   * Retrieve a single Mendeley document by UUID with `view=all` and normalize into CanonicalReference.
   */
  async getDocument(documentId: string): Promise<CanonicalReference> {
    const url = new URL(`${this.baseUrl}/documents/${encodeURIComponent(documentId)}`);
    url.searchParams.set('view', 'all');
    const { data } = await this.getJson<MendeleyApiDocument>(
      url.toString(),
      'application/vnd.mendeley-document.1+json',
    );
    return mapMendeleyDocumentToCanonical(data);
  }

  /**
   * List documents across the user's library, a specific group, and/or a specific collection folder.
   * Automatically follows cursor pagination and normalizes every record into CSL-JSON CanonicalReference.
   */
  async listDocuments(options?: {
    folderId?: string;
    groupId?: string;
    includeTrashed?: boolean;
  }): Promise<CanonicalReference[]> {
    const url = new URL(`${this.baseUrl}/documents`);
    url.searchParams.set('view', 'all');
    url.searchParams.set('limit', String(this.pageLimit));
    if (options?.groupId) {
      url.searchParams.set('group_id', options.groupId);
    }

    const folderDocIdSet = options?.folderId
      ? new Set(await this.listFolderDocumentIds(options.folderId, { groupId: options.groupId }))
      : null;

    const rawDocs = await this.getPaginated<MendeleyApiDocument>(
      url.toString(),
      'application/vnd.mendeley-document.1+json',
    );

    const byId = new Map<string, CanonicalReference>();
    for (const doc of rawDocs) {
      if (!options?.includeTrashed && doc.trashed) {
        continue;
      }
      if (folderDocIdSet && !folderDocIdSet.has(doc.id)) {
        continue;
      }
      const folderIds = options?.folderId
        ? Array.from(new Set([...(doc.folder_uuids ?? []), options.folderId]))
        : doc.folder_uuids;
      byId.set(doc.id, mapMendeleyDocumentToCanonical(doc, { folderIds }));
    }

    // Fetch any folder member UUIDs that weren't returned in the general listing
    if (folderDocIdSet && options?.folderId) {
      for (const missingId of folderDocIdSet) {
        if (!byId.has(missingId)) {
          const single = await this.getDocument(missingId);
          if (!options.includeTrashed && single.raw_metadata?.trashed === true) {
            continue;
          }
          single.folder_ids = Array.from(
            new Set([...(single.folder_ids ?? []), options.folderId]),
          );
          byId.set(missingId, single);
        }
      }
    }

    return Array.from(byId.values());
  }
}
