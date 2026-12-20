import { metric } from '@vercel/functions';

const MENDELEY_TOKEN_ENDPOINT = 'https://api.mendeley.com/oauth/token';
const ALLOWED_BODY_KEYS = [
  'grant_type',
  'code',
  'redirect_uri',
  'code_verifier',
  'refresh_token',
] as const;

function normalizeGrantTypeTag(raw: string | null): string {
  if (raw === 'authorization_code') return 'authorization_code';
  if (raw === 'refresh_token') return 'refresh_token';
  return 'other';
}

export async function GET(): Promise<Response> {
  const defaultClientId = process.env.MENDELEY_CLIENT_ID?.trim() || null;
  const hasServerSecret = Boolean(process.env.MENDELEY_CLIENT_SECRET?.trim());
  return Response.json(
    {
      ok: true,
      service: 'mcr-word-addin-oauth-proxy',
      manuscriptDataAccepted: false,
      defaultClientId,
      hasServerSecret,
    },
    {
      status: 200,
      headers: {
        'Cache-Control': 'no-store',
      },
    },
  );
}

export async function POST(request: Request): Promise<Response> {
  const startedAt = performance.now();
  let outcome = 'error';
  let grantTag = 'other';

  try {
    const rawBody = await request.text();
    const incoming = new URLSearchParams(rawBody);
    const grantType = incoming.get('grant_type');
    grantTag = normalizeGrantTypeTag(grantType);

    if (grantType !== 'authorization_code' && grantType !== 'refresh_token') {
      outcome = 'bad_request';
      return Response.json(
        {
          error: 'unsupported_grant_type',
          error_description: 'Only authorization_code and refresh_token grants are supported.',
        },
        { status: 400, headers: { 'Cache-Control': 'no-store' } },
      );
    }

    const incomingAuth = request.headers.get('authorization')?.trim() ?? '';
    const clientId = incoming.get('client_id')?.trim() || process.env.MENDELEY_CLIENT_ID?.trim() || '';
    const serverSecret = process.env.MENDELEY_CLIENT_SECRET?.trim() || '';

    const forwardBody = new URLSearchParams();
    for (const key of ALLOWED_BODY_KEYS) {
      const val = incoming.get(key);
      if (val) {
        forwardBody.set(key, val);
      }
    }

    const upstreamHeaders: Record<string, string> = {
      'Content-Type': 'application/x-www-form-urlencoded',
      Accept: 'application/json',
    };

    if (incomingAuth.toLowerCase().startsWith('basic ')) {
      upstreamHeaders['Authorization'] = incomingAuth;
    } else if (clientId && serverSecret) {
      const basic = Buffer.from(`${clientId}:${serverSecret}`, 'utf-8').toString('base64');
      upstreamHeaders['Authorization'] = `Basic ${basic}`;
    } else if (clientId) {
      forwardBody.set('client_id', clientId);
    } else {
      outcome = 'missing_credentials';
      return Response.json(
        {
          error: 'invalid_client',
          error_description:
            'Missing Mendeley Client ID / Client Secret. Provide them in the Library panel or configure MENDELEY_CLIENT_ID and MENDELEY_CLIENT_SECRET on Vercel.',
        },
        { status: 400, headers: { 'Cache-Control': 'no-store' } },
      );
    }

    const upstream = await fetch(MENDELEY_TOKEN_ENDPOINT, {
      method: 'POST',
      headers: upstreamHeaders,
      body: forwardBody.toString(),
      signal: request.signal,
    });

    const responseText = await upstream.text();
    outcome = upstream.ok ? 'success' : 'upstream_error';

    if (!upstream.ok) {
      console.error(
        `[mcr-addin-oauth] Mendeley token exchange returned HTTP ${upstream.status} for grant_type=${grantTag}`,
      );
    }

    return new Response(responseText, {
      status: upstream.status,
      headers: {
        'Content-Type': 'application/json; charset=utf-8',
        'Cache-Control': 'no-store',
      },
    });
  } catch (err) {
    outcome = 'exception';
    console.error(
      '[mcr-addin-oauth] Unexpected error during Mendeley token exchange:',
      err instanceof Error ? err.message : 'unknown error',
    );
    return Response.json(
      {
        error: 'server_error',
        error_description: 'Token proxy failed to reach Mendeley OAuth endpoint.',
      },
      { status: 502, headers: { 'Cache-Control': 'no-store' } },
    );
  } finally {
    metric('mendeley_oauth.token_exchange', 1, { outcome, grant_type: grantTag });
    metric('mendeley_oauth.duration_ms', Math.round(performance.now() - startedAt), {
      outcome,
      grant_type: grantTag,
    });
  }
}

export default {
  async fetch(request: Request): Promise<Response> {
    if (request.method === 'GET') return GET();
    if (request.method === 'POST') return POST(request);
    return Response.json({ error: 'method_not_allowed' }, { status: 405 });
  },
};
