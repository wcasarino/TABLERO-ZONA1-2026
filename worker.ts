interface AssetsFetcher {
  fetch: (input: RequestInfo | URL, init?: RequestInit) => Promise<Response>;
}

interface Env {
  ASSETS: AssetsFetcher;
  SHEET_URL?: string;
}

const DEFAULT_SHEET_URL =
  'https://docs.google.com/spreadsheets/d/10T3xTR2c___k3Pq6ywipGPFG8t8i3eKPrbEgaXcSeqM/edit?usp=sharing';

const CORS_HEADERS: Record<string, string> = {
  'Access-Control-Allow-Origin': '*',
  'Access-Control-Allow-Methods': 'GET, POST, OPTIONS',
  'Access-Control-Allow-Headers': 'Content-Type',
};

function jsonResponse(data: unknown, status = 200): Response {
  return new Response(JSON.stringify(data), {
    status,
    headers: {
      'Content-Type': 'application/json; charset=utf-8',
      'Cache-Control': 'no-store',
      ...CORS_HEADERS,
    },
  });
}

async function resolveSheetUrl(request: Request, env: Env, fallbackUrl?: string): Promise<string> {
  if (env.SHEET_URL && env.SHEET_URL.trim()) {
    return env.SHEET_URL.trim();
  }

  try {
    const linkAssetUrl = new URL('/link.txt', request.url);
    const assetRes = await env.ASSETS.fetch(new Request(linkAssetUrl.toString()));
    if (assetRes.ok) {
      const content = (await assetRes.text()).trim();
      if (content && !content.startsWith('<!DOCTYPE') && !content.startsWith('<html')) {
        return content;
      }
    }
  } catch (err) {
    console.warn('No se pudo leer /link.txt desde ASSETS:', err);
  }

  if (fallbackUrl && fallbackUrl.trim()) {
    return fallbackUrl.trim();
  }

  return DEFAULT_SHEET_URL;
}

function buildExportUrl(rawUrl: string): string {
  const trimmed = rawUrl.trim();
  if (!trimmed.includes('/') && trimmed.length >= 15) {
    return `https://docs.google.com/spreadsheets/d/${trimmed}/export?format=xlsx`;
  }
  const match = trimmed.match(/\/spreadsheets\/d\/([a-zA-Z0-9-_]+)/);
  if (match && match[1]) {
    return `https://docs.google.com/spreadsheets/d/${match[1]}/export?format=xlsx`;
  }
  return trimmed;
}

async function handleSheetsFetch(request: Request, env: Env): Promise<Response> {
  try {
    let bodyUrl: string | undefined;
    if (request.method === 'POST') {
      try {
        const body = (await request.json()) as { url?: string } | null;
        if (body && typeof body.url === 'string') {
          bodyUrl = body.url;
        }
      } catch {
        // Optional body
      }
    } else {
      const reqUrl = new URL(request.url);
      const paramUrl = reqUrl.searchParams.get('url');
      if (paramUrl) bodyUrl = paramUrl;
    }

    const rawUrl = await resolveSheetUrl(request, env, bodyUrl);
    if (!rawUrl || !rawUrl.trim()) {
      return jsonResponse({ error: 'No se encontró la URL de la planilla en link.txt.' }, 400);
    }

    const exportUrl = buildExportUrl(rawUrl);
    const fetchResponse = await fetch(exportUrl, {
      headers: {
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64)',
      },
      redirect: 'follow',
    });

    if (!fetchResponse.ok) {
      return jsonResponse(
        {
          error: `Error al descargar Google Sheet (${fetchResponse.status}: ${fetchResponse.statusText}). Verifique que la planilla esté configurada como "Cualquier persona con el vínculo puede ver".`,
        },
        fetchResponse.status
      );
    }

    const contentType = fetchResponse.headers.get('content-type') || '';
    const arrayBuffer = await fetchResponse.arrayBuffer();

    if (contentType.includes('text/html') || arrayBuffer.byteLength < 500) {
      const preview = new TextDecoder().decode(arrayBuffer.slice(0, 500));
      if (preview.includes('<html') || preview.includes('<!DOCTYPE') || preview.includes('ServiceLogin')) {
        return jsonResponse(
          {
            error:
              'Acceso denegado a Google Sheets: La planilla no tiene permisos públicos de lectura. En Google Sheets, haga clic en "Compartir" -> en "Acceso general" elija "Cualquier persona que tenga el vínculo" -> Rol "Lector".',
          },
          403
        );
      }
    }

    return new Response(arrayBuffer, {
      status: 200,
      headers: {
        'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        'Content-Disposition': 'attachment; filename="DATOS.xlsx"',
        'Cache-Control': 'no-store',
        ...CORS_HEADERS,
      },
    });
  } catch (err: unknown) {
    const message = err instanceof Error ? err.message : 'Error al conectar con Google Sheets';
    return jsonResponse({ error: message }, 500);
  }
}

export default {
  async fetch(request: Request, env: Env): Promise<Response> {
    const url = new URL(request.url);
    const pathname = url.pathname;

    if (pathname.startsWith('/api/')) {
      if (request.method === 'OPTIONS') {
        return new Response(null, { status: 204, headers: CORS_HEADERS });
      }

      if (pathname === '/api/test-connection' && request.method === 'GET') {
        const sheetUrl = await resolveSheetUrl(request, env);
        return jsonResponse({
          connected: true,
          persistent: false,
          mode: 'Cloudflare Worker / Google Sheets',
          hasSheetUrl: Boolean(sheetUrl),
          sheetUrl,
        });
      }

      if (pathname === '/api/sheets/config') {
        if (request.method === 'GET') {
          const sheetUrl = await resolveSheetUrl(request, env);
          return jsonResponse({ sheetUrl });
        }
        if (request.method === 'POST') {
          const sheetUrl = await resolveSheetUrl(request, env);
          return jsonResponse({ success: true, sheetUrl });
        }
      }

      if (pathname === '/api/sheets/fetch' && (request.method === 'POST' || request.method === 'GET')) {
        return handleSheetsFetch(request, env);
      }

      // Stateless read/write fallbacks for edge deployment
      if (
        request.method === 'GET' &&
        (pathname === '/api/turnos' ||
          pathname === '/api/guardias' ||
          pathname === '/api/profesionales' ||
          pathname === '/api/agendas')
      ) {
        return jsonResponse([]);
      }

      if (request.method === 'GET' && pathname === '/api/fecha-agenda') {
        return jsonResponse(null);
      }

      if (
        request.method === 'POST' &&
        (pathname.startsWith('/api/turnos/') ||
          pathname.startsWith('/api/guardias/') ||
          pathname.startsWith('/api/profesionales/') ||
          pathname.startsWith('/api/agendas/') ||
          pathname.startsWith('/api/fecha-agenda/'))
      ) {
        return jsonResponse({ success: true, stateless: true });
      }

      return jsonResponse({ error: 'API route not found' }, 404);
    }

    return env.ASSETS.fetch(request);
  },
};
