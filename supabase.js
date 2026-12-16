// Supabase REST Client + Local Cache Fallback for Pharmacy Daily Records
export const SUPABASE_URL = 'https://ixcygrxrtvvcyejyblkh.supabase.co';
export const SUPABASE_ANON_KEY =
  'eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9.eyJpc3MiOiJzdXBhYmFzZSIsInJlZiI6Iml4Y3lncnhydHZ2Y3llanlibGtoIiwicm9sZSI6ImFub24iLCJpYXQiOjE3OTc0MTg0MTgsImV4cCI6MjExMjk5NDQxOH0.OtHcoumxoRJpMlihY2BLK7HxzYBf-uwAxcOu-CgiCJU';

const TABLE = 'pharmacy_daily_records';
const LOCAL_PREFIX = 'mono_pharmacy_records_v1';

export const SQL_SCHEMA_SNIPPET = `CREATE TABLE IF NOT EXISTS public.pharmacy_daily_records (
  id UUID DEFAULT gen_random_uuid() PRIMARY KEY,
  pharmacy_code TEXT NOT NULL,
  month_key TEXT NOT NULL,
  day_number INTEGER NOT NULL CHECK (day_number >= 1 AND day_number <= 31),
  ts_target NUMERIC DEFAULT 0,
  ts_pct NUMERIC DEFAULT 0,
  casurance_pct NUMERIC DEFAULT 0,
  nupco_pct NUMERIC DEFAULT 0,
  own_brand_target NUMERIC DEFAULT 0,
  own_brand_ach_pct NUMERIC DEFAULT 0,
  own_brand_share NUMERIC DEFAULT 0,
  boosting_diamond_pct NUMERIC DEFAULT 0,
  boosting_gold_pct NUMERIC DEFAULT 0,
  boosting_silver_pct NUMERIC DEFAULT 0,
  monthly_growth NUMERIC DEFAULT 0,
  region TEXT,
  currency TEXT DEFAULT 'SAR',
  raw_excel_data JSONB DEFAULT '{}'::jsonb,
  source_filename TEXT,
  created_at TIMESTAMPTZ DEFAULT NOW(),
  updated_at TIMESTAMPTZ DEFAULT NOW(),
  CONSTRAINT unique_pharmacy_month_day UNIQUE (pharmacy_code, month_key, day_number)
);
ALTER TABLE public.pharmacy_daily_records ENABLE ROW LEVEL SECURITY;
CREATE POLICY "Allow anon full access" ON public.pharmacy_daily_records FOR ALL TO anon, authenticated USING (true) WITH CHECK (true);`;

function headers(extra = {}) {
  return {
    apikey: SUPABASE_ANON_KEY,
    Authorization: `Bearer ${SUPABASE_ANON_KEY}`,
    'Content-Type': 'application/json',
    ...extra,
  };
}

function localKey(pharmacyCode, monthKey) {
  return `${LOCAL_PREFIX}:${pharmacyCode}:${monthKey}`;
}

export function readLocalMonth(pharmacyCode, monthKey) {
  try {
    const raw = localStorage.getItem(localKey(pharmacyCode, monthKey));
    return raw ? JSON.parse(raw) : [];
  } catch {
    return [];
  }
}

export function writeLocalMonth(pharmacyCode, monthKey, rows) {
  try {
    const sorted = [...rows].sort((a, b) => a.day_number - b.day_number);
    localStorage.setItem(localKey(pharmacyCode, monthKey), JSON.stringify(sorted));
  } catch {
    // ignore quota errors
  }
}

export async function checkSupabaseHealth() {
  try {
    const res = await fetch(`${SUPABASE_URL}/rest/v1/${TABLE}?select=id&limit=1`, {
      headers: headers(),
    });
    if (res.ok) return { ready: true, status: 'connected' };
    const body = await res.json().catch(() => ({}));
    if (res.status === 404 || body.code === 'PGRST205') {
      return { ready: false, status: 'missing_table', message: body.message };
    }
    return { ready: false, status: 'error', message: body.message || res.statusText };
  } catch (err) {
    return { ready: false, status: 'offline', message: err.message };
  }
}

export async function fetchMonthRecords(pharmacyCode, monthKey) {
  const localRows = readLocalMonth(pharmacyCode, monthKey);
  try {
    const url = `${SUPABASE_URL}/rest/v1/${TABLE}?pharmacy_code=eq.${encodeURIComponent(
      pharmacyCode
    )}&month_key=eq.${encodeURIComponent(monthKey)}&order=day_number.asc`;
    const res = await fetch(url, { headers: headers() });
    if (!res.ok) {
      return { rows: localRows, source: 'local' };
    }
    const remoteRows = await res.json();
    // Merge remote with any unsynced local rows if remote is empty
    if (remoteRows.length > 0) {
      writeLocalMonth(pharmacyCode, monthKey, remoteRows);
      return { rows: remoteRows, source: 'supabase' };
    }
    return { rows: localRows, source: 'supabase' };
  } catch {
    return { rows: localRows, source: 'local' };
  }
}

export async function upsertRecords(pharmacyCode, monthKey, records) {
  // Always update local cache first for instant UI
  const existing = readLocalMonth(pharmacyCode, monthKey);
  const map = new Map(existing.map((r) => [Number(r.day_number), r]));
  const normalized = records.map((rec) => {
    const clean = {
      pharmacy_code: pharmacyCode,
      month_key: monthKey,
      day_number: Number(rec.day_number),
      ts_target: Number(rec.ts_target ?? 0),
      ts_pct: Number(rec.ts_pct ?? 0),
      casurance_pct: Number(rec.casurance_pct ?? 0),
      nupco_pct: Number(rec.nupco_pct ?? 0),
      own_brand_target: Number(rec.own_brand_target ?? 0),
      own_brand_ach_pct: Number(rec.own_brand_ach_pct ?? 0),
      own_brand_share: Number(rec.own_brand_share ?? 0),
      boosting_diamond_pct: Number(rec.boosting_diamond_pct ?? 0),
      boosting_gold_pct: Number(rec.boosting_gold_pct ?? 0),
      boosting_silver_pct: Number(rec.boosting_silver_pct ?? 0),
      monthly_growth: Number(rec.monthly_growth ?? 0),
      region: rec.region || null,
      currency: rec.currency || 'SAR',
      raw_excel_data: rec.raw_excel_data || {},
      source_filename: rec.source_filename || null,
    };
    map.set(clean.day_number, clean);
    return clean;
  });

  const merged = Array.from(map.values()).sort((a, b) => a.day_number - b.day_number);
  writeLocalMonth(pharmacyCode, monthKey, merged);

  try {
    const res = await fetch(
      `${SUPABASE_URL}/rest/v1/${TABLE}?on_conflict=pharmacy_code,month_key,day_number`,
      {
        method: 'POST',
        headers: headers({ Prefer: 'resolution=merge-duplicates,return=representation' }),
        body: JSON.stringify(normalized),
      }
    );
    if (res.ok) {
      const saved = await res.json();
      return { ok: true, synced: true, rows: merged, saved };
    }
    return { ok: true, synced: false, rows: merged };
  } catch {
    return { ok: true, synced: false, rows: merged };
  }
}

export async function deleteDayRecord(pharmacyCode, monthKey, dayNumber) {
  const existing = readLocalMonth(pharmacyCode, monthKey);
  const removed = existing.find((r) => Number(r.day_number) === Number(dayNumber));
  const remaining = existing.filter((r) => Number(r.day_number) !== Number(dayNumber));
  writeLocalMonth(pharmacyCode, monthKey, remaining);

  try {
    const url = `${SUPABASE_URL}/rest/v1/${TABLE}?pharmacy_code=eq.${encodeURIComponent(
      pharmacyCode
    )}&month_key=eq.${encodeURIComponent(monthKey)}&day_number=eq.${Number(dayNumber)}`;
    const res = await fetch(url, { method: 'DELETE', headers: headers() });
    return { ok: true, synced: res.ok, remaining, removed };
  } catch {
    return { ok: true, synced: false, remaining, removed };
  }
}

export async function clearMonthRecords(pharmacyCode, monthKey) {
  const previous = readLocalMonth(pharmacyCode, monthKey);
  writeLocalMonth(pharmacyCode, monthKey, []);

  try {
    const url = `${SUPABASE_URL}/rest/v1/${TABLE}?pharmacy_code=eq.${encodeURIComponent(
      pharmacyCode
    )}&month_key=eq.${encodeURIComponent(monthKey)}`;
    const res = await fetch(url, { method: 'DELETE', headers: headers() });
    return { ok: true, synced: res.ok, previous };
  } catch {
    return { ok: true, synced: false, previous };
  }
}
