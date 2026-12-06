import fs from 'node:fs/promises';
import path from 'node:path';

export interface SiteStatusRecord {
  isOnline: boolean;
  updatedAt: string;
  updatedBy: string;
  storage: 'supabase' | 'local-file';
}

export class StorageConfigurationError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'StorageConfigurationError';
  }
}

interface SupabaseSiteSettingsRow {
  id: number;
  is_online: boolean;
  updated_at: string;
  updated_by: string;
}

const LOCAL_FALLBACK_FILE = path.resolve(
  process.cwd(),
  'node_modules',
  '.cache',
  'site-status.json',
);

function getSupabaseCredentials(): { url: string; serviceRoleKey: string } | null {
  const url = (process.env.SUPABASE_URL || '').trim().replace(/\/+$/, '');
  const serviceRoleKey = (process.env.SUPABASE_SERVICE_ROLE_KEY || '').trim();

  if (!url || !serviceRoleKey) {
    if (process.env.VERCEL === '1') {
      throw new StorageConfigurationError(
        'SUPABASE_URL and SUPABASE_SERVICE_ROLE_KEY must be configured in Vercel environment variables.',
      );
    }
    return null;
  }

  try {
    const parsed = new URL(url);
    if (parsed.protocol !== 'https:' && parsed.protocol !== 'http:') {
      throw new Error('Invalid protocol');
    }
  } catch {
    throw new StorageConfigurationError(
      `SUPABASE_URL is not a valid URL (got "${url}"). Expected https://<project-ref>.supabase.co`,
    );
  }

  return { url, serviceRoleKey };
}

async function supabaseFetch(endpoint: string, init: RequestInit): Promise<Response> {
  try {
    return await fetch(endpoint, init);
  } catch (err) {
    const host = new URL(endpoint).host;
    const cause =
      err instanceof Error && 'cause' in err && err.cause instanceof Error
        ? err.cause.message
        : err instanceof Error
          ? err.message
          : String(err);
    throw new Error(`Supabase request to ${host} failed: ${cause}`);
  }
}

async function readLocalFallback(): Promise<SiteStatusRecord> {
  try {
    const raw = await fs.readFile(LOCAL_FALLBACK_FILE, 'utf8');
    const parsed = JSON.parse(raw) as Partial<SiteStatusRecord>;
    return {
      isOnline: typeof parsed.isOnline === 'boolean' ? parsed.isOnline : true,
      updatedAt: typeof parsed.updatedAt === 'string' ? parsed.updatedAt : new Date().toISOString(),
      updatedBy: typeof parsed.updatedBy === 'string' ? parsed.updatedBy : 'system',
      storage: 'local-file',
    };
  } catch {
    const initial: SiteStatusRecord = {
      isOnline: true,
      updatedAt: new Date().toISOString(),
      updatedBy: 'system',
      storage: 'local-file',
    };
    await writeLocalFallback(initial);
    return initial;
  }
}

async function writeLocalFallback(record: SiteStatusRecord): Promise<void> {
  await fs.mkdir(path.dirname(LOCAL_FALLBACK_FILE), { recursive: true });
  await fs.writeFile(LOCAL_FALLBACK_FILE, JSON.stringify(record, null, 2), 'utf8');
}

export async function getSiteStatus(): Promise<SiteStatusRecord> {
  const creds = getSupabaseCredentials();
  if (!creds) {
    return readLocalFallback();
  }

  const endpoint = `${creds.url}/rest/v1/site_settings?id=eq.1&select=id,is_online,updated_at,updated_by`;
  const response = await supabaseFetch(endpoint, {
    method: 'GET',
    headers: {
      apikey: creds.serviceRoleKey,
      Authorization: `Bearer ${creds.serviceRoleKey}`,
      Accept: 'application/json',
    },
    cache: 'no-store',
  });

  if (!response.ok) {
    const errorText = await response.text();
    throw new Error(`Supabase read failed (${response.status}): ${errorText}`);
  }

  const rows = (await response.json()) as SupabaseSiteSettingsRow[];
  if (rows.length === 0) {
    return setSiteStatus(true, 'system');
  }

  const row = rows[0];
  return {
    isOnline: Boolean(row.is_online),
    updatedAt: row.updated_at,
    updatedBy: row.updated_by || 'admin',
    storage: 'supabase',
  };
}

export async function setSiteStatus(
  isOnline: boolean,
  updatedBy: string,
): Promise<SiteStatusRecord> {
  const now = new Date().toISOString();
  const creds = getSupabaseCredentials();

  if (!creds) {
    const nextRecord: SiteStatusRecord = {
      isOnline,
      updatedAt: now,
      updatedBy,
      storage: 'local-file',
    };
    await writeLocalFallback(nextRecord);
    return nextRecord;
  }

  const endpoint = `${creds.url}/rest/v1/site_settings?on_conflict=id`;
  const response = await supabaseFetch(endpoint, {
    method: 'POST',
    headers: {
      apikey: creds.serviceRoleKey,
      Authorization: `Bearer ${creds.serviceRoleKey}`,
      'Content-Type': 'application/json',
      Prefer: 'resolution=merge-duplicates,return=representation',
    },
    body: JSON.stringify({
      id: 1,
      is_online: isOnline,
      updated_at: now,
      updated_by: updatedBy,
    }),
  });

  if (!response.ok) {
    const errorText = await response.text();
    throw new Error(`Supabase update failed (${response.status}): ${errorText}`);
  }

  const rows = (await response.json()) as SupabaseSiteSettingsRow[];
  const row = rows[0];
  return {
    isOnline: row ? Boolean(row.is_online) : isOnline,
    updatedAt: row ? row.updated_at : now,
    updatedBy: row ? row.updated_by : updatedBy,
    storage: 'supabase',
  };
}
