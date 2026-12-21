import { metric } from '@vercel/functions';

const MENDELEY_API_ORIGIN = 'https://api.mendeley.com';
const ALLOWED_PATH_REGEX =
  /^\/(?:folders(?:\/[A-Za-z0-9_-]+\/documents)?|groups|documents(?:\/[A-Za-z0-9_-]+)?)(?:\?[A-Za-z0-9_=&.%+-]*)?$/;

function classifyResourceTag(pathname: string): string {
  if (pathname.startsWith('/folders')) return 'folders';
  if (pathname.startsWith('/groups')) return 'groups';
  if (pathname.startsWith('/documents')) return 'documents';
  return 'other';
}

export async function GET(request: Request): Promise<Response> {
  const startedAt = performance.now();
  let outcome = 'error';
  let resource = 'other';

  try {
    const reqUrl = new URL(request.url);
    const rawPath = reqUrl.searchParams.get('path')?.trim() ?? '';

    if (!rawPath || !ALLOWED_PATH_REGEX.test(rawPath)) {
      outcome = 'bad_request';
      return Response.json(
        {
          error: 'invalid_path',
          error_description:
            'Only read-only Mendeley /folders, /groups, and /documents endpoints are permitted.',
        },
        { status: 400, headers: { 'Cache-Control': 'no-store' } },
      );
    }

    const upstreamUrl = new URL(rawPath, MENDELEY_API_ORIGIN);
    if (upstreamUrl.origin !== MENDELEY_API_ORIGIN) {
      outcome = 'bad_request';
      return Response.json({ error: 'invalid_origin' }, { status: 400 });
    }
    resource = classifyResourceTag(upstreamUrl.pathname);

    const authHeader = request.headers.get('authorization')?.trim() ?? '';
    if (!authHeader.toLowerCase().startsWith('bearer ')) {
      outcome = 'unauthorized';
      return Response.json(
        { error: 'missing_bearer_token' },
        { status: 401, headers: { 'Cache-Control': 'no-store' } },
      );
    }

    const acceptHeader = request.headers.get('accept') ?? 'application/json';
    const upstream = await fetch(upstreamUrl.toString(), {
      method: 'GET',
      headers: {
        Authorization: authHeader,
        Accept: acceptHeader,
      },
      signal: request.signal,
    });

    const bodyText = await upstream.text();
    outcome = upstream.ok ? 'success' : 'upstream_error';

    const responseHeaders = new Headers({
      'Content-Type': upstream.headers.get('content-type') ?? 'application/json; charset=utf-8',
      'Cache-Control': 'no-store',
    });
    const linkHeader = upstream.headers.get('link');
    if (linkHeader) {
      responseHeaders.set('Link', linkHeader);
    }

    return new Response(bodyText, {
      status: upstream.status,
      headers: responseHeaders,
    });
  } catch (err) {
    outcome = 'exception';
    console.error(
      '[mcr-addin-mendeley-proxy] Upstream request failed:',
      err instanceof Error ? err.message : 'unknown error',
    );
    return Response.json(
      {
        error: 'bad_gateway',
        error_description: 'Failed to reach Mendeley REST API.',
      },
      { status: 502, headers: { 'Cache-Control': 'no-store' } },
    );
  } finally {
    metric('mendeley_api.proxy_request', 1, { outcome, resource });
    metric('mendeley_api.proxy_duration_ms', Math.round(performance.now() - startedAt), {
      outcome,
      resource,
    });
  }
}

export default {
  async fetch(request: Request): Promise<Response> {
    if (request.method === 'GET') return GET(request);
    return Response.json({ error: 'method_not_allowed' }, { status: 405 });
  },
};
