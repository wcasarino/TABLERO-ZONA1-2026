import * as XLSX from 'xlsx';
import { Turno, Profesional, Guardia, Agenda, FechaAgenda } from './types';

const DEFAULT_SHEET_URL =
  'https://docs.google.com/spreadsheets/d/10T3xTR2c___k3Pq6ywipGPFG8t8i3eKPrbEgaXcSeqM/edit?usp=sharing';

export enum OperationType {
  CREATE = 'create',
  UPDATE = 'update',
  DELETE = 'delete',
  LIST = 'list',
  GET = 'get',
  WRITE = 'write',
}

interface ApiErrorInfo {
  error: string;
  operationType: OperationType;
  path: string | null;
}

function handleApiError(error: unknown, operationType: OperationType, path: string | null): never {
  const errInfo: ApiErrorInfo = {
    error: error instanceof Error ? error.message : String(error),
    operationType,
    path
  };
  console.error('API Error: ', JSON.stringify(errInfo));
  throw new Error(JSON.stringify(errInfo));
}

export interface BackendStatus {
  connected: boolean;
  persistent: boolean;
}

let cachedBackendConnected: boolean | null = null;

// Validate backend connection and persistence capability
export async function getBackendStatus(): Promise<BackendStatus> {
  try {
    const res = await fetch('/api/test-connection', { cache: 'no-store' });
    if (!res.ok) {
      cachedBackendConnected = false;
      return { connected: false, persistent: false };
    }
    const contentType = res.headers.get('content-type') || '';
    if (!contentType.includes('application/json')) {
      cachedBackendConnected = false;
      return { connected: false, persistent: false };
    }
    const data = await res.json();
    const connected = Boolean(data.connected);
    const persistent = connected && data.persistent !== false;
    cachedBackendConnected = connected;
    return { connected, persistent };
  } catch (error) {
    console.error("Connection test failed:", error);
    cachedBackendConnected = false;
    return { connected: false, persistent: false };
  }
}

export async function testConnection(): Promise<boolean> {
  const status = await getBackendStatus();
  return status.connected;
}

// Get Google Sheets configuration
export async function getSheetsConfig(): Promise<{ sheetUrl: string }> {
  try {
    const res = await fetch('/api/sheets/config');
    if (!res.ok) return { sheetUrl: '' };
    const contentType = res.headers.get('content-type') || '';
    if (!contentType.includes('application/json')) return { sheetUrl: '' };
    return await res.json();
  } catch {
    return { sheetUrl: '' };
  }
}

// Save Google Sheets configuration
export async function saveSheetsConfig(sheetUrl: string): Promise<void> {
  const apiPath = '/api/sheets/config';
  try {
    const res = await fetch(apiPath, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ sheetUrl })
    });
    if (!res.ok) throw new Error(`HTTP error ${res.status}`);
  } catch (error) {
    handleApiError(error, OperationType.WRITE, apiPath);
  }
}

async function resolveClientSheetUrl(explicitUrl?: string): Promise<string> {
  if (explicitUrl && explicitUrl.trim()) {
    return explicitUrl.trim();
  }

  if (cachedBackendConnected) {
    const config = await getSheetsConfig();
    if (config.sheetUrl && config.sheetUrl.trim()) {
      return config.sheetUrl.trim();
    }
  }

  try {
    const res = await fetch('/link.txt', { cache: 'no-store' });
    if (res.ok) {
      const contentType = res.headers.get('content-type') || '';
      if (!contentType.includes('text/html')) {
        const text = (await res.text()).trim();
        if (text && !text.startsWith('<')) {
          return text;
        }
      }
    }
  } catch {
    // Fallback to DEFAULT_SHEET_URL
  }

  return DEFAULT_SHEET_URL;
}

function extractSpreadsheetId(rawUrl: string): string | null {
  const trimmed = rawUrl.trim();
  if (!trimmed) return null;
  if (!trimmed.includes('/') && trimmed.length >= 15) {
    return trimmed;
  }
  const match = trimmed.match(/\/spreadsheets\/d\/([a-zA-Z0-9-_]+)/);
  return match?.[1] ?? null;
}

function normHeader(value: unknown): string {
  return String(value ?? '')
    .trim()
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '');
}

async function fetchCsvSheet(spreadsheetId: string, sheetName: string): Promise<string> {
  const csvUrl = `https://docs.google.com/spreadsheets/d/${spreadsheetId}/gviz/tq?tqx=out:csv&sheet=${encodeURIComponent(sheetName)}`;
  const res = await fetch(csvUrl, { cache: 'no-store' });
  if (!res.ok) {
    throw new Error(
      `Error al descargar la hoja "${sheetName}" de Google Sheets (${res.status}). Verifique que la planilla esté compartida como "Cualquier persona con el vínculo puede ver".`
    );
  }
  const contentType = res.headers.get('content-type') || '';
  const text = await res.text();
  if (contentType.includes('text/html') || text.trimStart().startsWith('<')) {
    throw new Error(
      'Acceso denegado a Google Sheets: La planilla no tiene permisos públicos de lectura. En Google Sheets, haga clic en "Compartir" -> en "Acceso general" elija "Cualquier persona que tenga el vínculo" -> Rol "Lector".'
    );
  }
  return text;
}

async function fetchGoogleSheetWorkbookDirectCsv(explicitUrl?: string): Promise<XLSX.WorkBook> {
  const rawUrl = await resolveClientSheetUrl(explicitUrl);
  const spreadsheetId = extractSpreadsheetId(rawUrl);
  if (!spreadsheetId) {
    throw new Error('La URL de la planilla en link.txt no es válida.');
  }

  const sheetSpecs: Array<{
    canonicalName: string;
    candidates: string[];
    matches: (headers: string[], rawRow0: unknown[]) => boolean;
  }> = [
    {
      canonicalName: 'Turnos',
      candidates: ['Turnos'],
      matches: (h) => h[0] === 'dpto' && (h.includes('atenciones') || h.includes('sin turno'))
    },
    {
      canonicalName: 'Profesionales',
      candidates: ['Profesionales'],
      matches: (h) => (h.includes('dni-pro') || h.includes('dni_pro')) && (h.includes('cargah') || h.includes('carga h') || h.includes('turesp'))
    },
    {
      canonicalName: 'Guardias',
      candidates: ['Guardias'],
      matches: (h) => h.includes('minutosespera') || h.includes('minutos espera') || (h.includes('diagnostico') && h.includes('urgencia'))
    },
    {
      canonicalName: 'Agendas',
      candidates: ['Agendas', 'Agenda'],
      matches: (h) => (h.includes('diasemana') || h.includes('dia semana')) && h.includes('progd')
    },
    {
      canonicalName: 'FechaAgenda',
      candidates: ['FechaAgenda', 'Fecha Agenda', 'Fecha_Agenda'],
      matches: (h, rawRow0) => {
        const nonEmpty = rawRow0.filter((cell) => String(cell ?? '').trim() !== '');
        const firstRaw = String(rawRow0[0] ?? '').trim();
        return (
          nonEmpty.length <= 2 &&
          ((h[0] ?? '').includes('fecha') || /^\d{1,2}[\/\-]\d{1,2}[\/\-]\d{4}$/.test(firstRaw))
        );
      }
    }
  ];

  const wb = XLSX.utils.book_new();

  await Promise.all(
    sheetSpecs.map(async (spec) => {
      for (const candidate of spec.candidates) {
        const csvText = await fetchCsvSheet(spreadsheetId, candidate);
        if (!csvText.trim()) continue;

        const parsed = XLSX.read(csvText, { type: 'string', raw: true });
        const firstSheetName = parsed.SheetNames[0];
        if (!firstSheetName) continue;

        const ws = parsed.Sheets[firstSheetName];
        const rows = XLSX.utils.sheet_to_json(ws, { header: 1 }) as unknown[][];
        const rawRow0 = rows[0] ?? [];
        const headers = rawRow0.map(normHeader);

        if (spec.matches(headers, rawRow0)) {
          XLSX.utils.book_append_sheet(wb, ws, spec.canonicalName);
          break;
        }
      }
    })
  );

  if (wb.SheetNames.length === 0) {
    throw new Error(
      'No se pudieron leer las hojas esperadas ("Turnos", "Guardias", "Profesionales", "Agendas", "FechaAgenda") desde Google Sheets.'
    );
  }

  return wb;
}

// Fetch Google Sheet workbook via backend/Worker proxy, with automatic direct CORS CSV fallback for static hosting
export async function fetchGoogleSheetWorkbook(url?: string): Promise<XLSX.WorkBook> {
  const apiPath = '/api/sheets/fetch';
  try {
    if (cachedBackendConnected === null) {
      await getBackendStatus();
    }

    if (cachedBackendConnected) {
      const res = await fetch(apiPath, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ url })
      });

      const contentType = res.headers.get('content-type') || '';

      if (res.ok && !contentType.includes('text/html')) {
        const buffer = await res.arrayBuffer();
        return XLSX.read(buffer, { type: 'array', cellDates: true });
      }

      if (contentType.includes('application/json') && res.status === 403) {
        const errJson = await res.json().catch(() => null);
        if (errJson?.error) {
          throw new Error(errJson.error);
        }
      }
    }

    // Fallback: static hosting (e.g. Cloudflare Workers static-only without worker.ts)
    return await fetchGoogleSheetWorkbookDirectCsv(url);
  } catch (error) {
    const msg = error instanceof Error ? error.message : String(error);
    if (msg.includes('Acceso denegado a Google Sheets')) {
      handleApiError(error, OperationType.GET, apiPath);
    }
    try {
      return await fetchGoogleSheetWorkbookDirectCsv(url);
    } catch (fallbackError) {
      handleApiError(fallbackError, OperationType.GET, apiPath);
    }
  }
}

// Fetch Google Sheet binary XLSX through backend or Worker proxy (with direct CSV fallback)
export async function fetchGoogleSheetBuffer(url?: string): Promise<ArrayBuffer> {
  const apiPath = '/api/sheets/fetch';
  try {
    const res = await fetch(apiPath, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ url })
    });

    const contentType = res.headers.get('content-type') || '';
    if (res.ok && !contentType.includes('text/html')) {
      return await res.arrayBuffer();
    }

    const wb = await fetchGoogleSheetWorkbookDirectCsv(url);
    return XLSX.write(wb, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer;
  } catch (error) {
    handleApiError(error, OperationType.GET, apiPath);
  }
}

// Fetch all turnos
export async function fetchTurnos(): Promise<Turno[]> {
  const apiPath = '/api/turnos';
  try {
    const res = await fetch(apiPath);
    if (!res.ok) throw new Error(`HTTP error ${res.status}`);
    return await res.json();
  } catch (error) {
    handleApiError(error, OperationType.LIST, apiPath);
  }
}

// Save list of turnos in bulk
export async function saveTurnos(newTurnos: Turno[]): Promise<void> {
  const apiPath = '/api/turnos/bulk';
  try {
    const res = await fetch(apiPath, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ turnos: newTurnos })
    });
    if (!res.ok) throw new Error(`HTTP error ${res.status}`);
  } catch (error) {
    handleApiError(error, OperationType.WRITE, apiPath);
  }
}

// Replace all turnos (deletes existing and sets new)
export async function replaceTurnos(newTurnos: Turno[]): Promise<void> {
  const apiPath = '/api/turnos/replace';
  try {
    const res = await fetch(apiPath, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ turnos: newTurnos })
    });
    if (!res.ok) throw new Error(`HTTP error ${res.status}`);
  } catch (error) {
    handleApiError(error, OperationType.WRITE, apiPath);
  }
}

// Clear specific turnos by ID
export async function clearAllTurnos(existingIds: string[]): Promise<void> {
  const apiPath = '/api/turnos/clear';
  try {
    const res = await fetch(apiPath, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ ids: existingIds })
    });
    if (!res.ok) throw new Error(`HTTP error ${res.status}`);
  } catch (error) {
    handleApiError(error, OperationType.DELETE, apiPath);
  }
}

// Fetch all profesionales
export async function fetchProfesionales(): Promise<Profesional[]> {
  const apiPath = '/api/profesionales';
  try {
    const res = await fetch(apiPath);
    if (!res.ok) throw new Error(`HTTP error ${res.status}`);
    return await res.json();
  } catch (error) {
    handleApiError(error, OperationType.LIST, apiPath);
  }
}

// Save list of profesionales in bulk
export async function saveProfesionales(newProf: Profesional[]): Promise<void> {
  const apiPath = '/api/profesionales/bulk';
  try {
    const res = await fetch(apiPath, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ profesionales: newProf })
    });
    if (!res.ok) throw new Error(`HTTP error ${res.status}`);
  } catch (error) {
    handleApiError(error, OperationType.WRITE, apiPath);
  }
}

// Replace all profesionales (deletes existing and sets new)
export async function replaceProfesionales(newProf: Profesional[]): Promise<void> {
  const apiPath = '/api/profesionales/replace';
  try {
    const res = await fetch(apiPath, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ profesionales: newProf })
    });
    if (!res.ok) throw new Error(`HTTP error ${res.status}`);
  } catch (error) {
    handleApiError(error, OperationType.WRITE, apiPath);
  }
}

// Clear specific profesionales
export async function clearAllProfesionales(existingIds: string[]): Promise<void> {
  const apiPath = '/api/profesionales/clear';
  try {
    const res = await fetch(apiPath, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ ids: existingIds })
    });
    if (!res.ok) throw new Error(`HTTP error ${res.status}`);
  } catch (error) {
    handleApiError(error, OperationType.DELETE, apiPath);
  }
}

// Fetch guardias
export async function fetchGuardias(): Promise<Guardia[]> {
  const apiPath = '/api/guardias';
  try {
    const res = await fetch(apiPath);
    if (!res.ok) throw new Error(`HTTP error ${res.status}`);
    return await res.json();
  } catch (error) {
    handleApiError(error, OperationType.LIST, apiPath);
  }
}

// Replace guardias
export async function replaceGuardias(newGuardias: Guardia[]): Promise<void> {
  const apiPath = '/api/guardias/replace';
  try {
    const res = await fetch(apiPath, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ guardias: newGuardias })
    });
    if (!res.ok) throw new Error(`HTTP error ${res.status}`);
  } catch (error) {
    handleApiError(error, OperationType.WRITE, apiPath);
  }
}

// Clear specific guardias
export async function clearAllGuardias(existingIds: string[]): Promise<void> {
  const apiPath = '/api/guardias/clear';
  try {
    const res = await fetch(apiPath, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ ids: existingIds })
    });
    if (!res.ok) throw new Error(`HTTP error ${res.status}`);
  } catch (error) {
    handleApiError(error, OperationType.DELETE, apiPath);
  }
}

// Fetch agendas
export async function fetchAgendas(): Promise<Agenda[]> {
  const apiPath = '/api/agendas';
  try {
    const res = await fetch(apiPath);
    if (!res.ok) throw new Error(`HTTP error ${res.status}`);
    return await res.json();
  } catch (error) {
    handleApiError(error, OperationType.LIST, apiPath);
  }
}

// Replace agendas
export async function replaceAgendas(data: Agenda[]): Promise<void> {
  const apiPath = '/api/agendas/replace';
  try {
    const res = await fetch(apiPath, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ data })
    });
    if (!res.ok) throw new Error(`HTTP error ${res.status}`);
  } catch (error) {
    handleApiError(error, OperationType.WRITE, apiPath);
  }
}

// Fetch fecha-agenda
export async function fetchFechaAgenda(): Promise<FechaAgenda | null> {
  const apiPath = '/api/fecha-agenda';
  try {
    const res = await fetch(apiPath);
    if (!res.ok) throw new Error(`HTTP error ${res.status}`);
    return await res.json();
  } catch (error) {
    handleApiError(error, OperationType.LIST, apiPath);
  }
}

// Replace fecha-agenda
export async function replaceFechaAgenda(data: FechaAgenda): Promise<void> {
  const apiPath = '/api/fecha-agenda/replace';
  try {
    const res = await fetch(apiPath, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ data })
    });
    if (!res.ok) throw new Error(`HTTP error ${res.status}`);
  } catch (error) {
    handleApiError(error, OperationType.WRITE, apiPath);
  }
}
