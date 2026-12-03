import { supabase } from './supabase';

/*
Semua dataset yang sebelumnya hanya ada di localStorage per peramban, kini dibagikan
lewat tabel `app_kv` di Supabase. localStorage tetap dipakai sebagai cache agar
halaman tetap cepat dan tetap terbaca saat offline.
*/

export const SHARED_STORAGE_KEYS = [
  'task_rev_map',
  'task_release_map',
  'task_type_map',
  'task_release_finish_map',
  'task_excluded_map',
  'subcon_wo_history_v1',
  'subcon_custom_descriptions_v1',
  'custom_drawing_numbers_v1',
  'custom_drawing_names_v1',
  'custom_subcon_members_v1',
  'imported_jobcard_ids_v1',
  'subkon_overtime_records_cache_v1',
  'timesheet_accomplishment_uploaded_v1',
] as const;

const inflight = new Map<string, Promise<void>>();

async function pushSharedKey(key: string): Promise<void> {
  const prev = inflight.get(key);
  const run = (async () => {
    try {
      if (prev) await prev.catch(() => {});
      let raw: string | null = null;
      try { raw = localStorage.getItem(key); } catch {}
      let value: unknown = null;
      if (raw !== null) {
        try { value = JSON.parse(raw); } catch { value = raw; }
      }
      const { error } = await supabase
        .from('app_kv')
        .upsert({ key, value: value as any, updated_at: new Date().toISOString() }, { onConflict: 'key' });
      if (error) console.warn(`Gagal sinkronisasi "${key}" ke database:`, error.message);
    } catch (e: any) {
      console.warn(`Gagal sinkronisasi "${key}" ke database:`, e?.message || e);
    } finally {
      inflight.delete(key);
    }
  })();
  inflight.set(key, run);
  return run;
}

/** Kirim perubahan satu dataset dari peramban ini ke database (panggil setelah menulis ke localStorage). */
export function syncKeyToDatabase(key: string): void {
  void pushSharedKey(key);
}

/** Ambil seluruh dataset bersama dari database dan timpa cache localStorage. */
export async function pullSharedStore(): Promise<void> {
  try {
    const { data, error } = await supabase.from('app_kv').select('key, value');
    if (error) {
      console.warn('Gagal memuat data bersama dari database:', error.message);
      return;
    }
    for (const row of data || []) {
      if (!row || typeof row.key !== 'string' || !SHARED_STORAGE_KEYS.includes(row.key as any)) continue;
      try {
        if (row.value === null || row.value === undefined) {
          localStorage.removeItem(row.key);
        } else {
          localStorage.setItem(row.key, JSON.stringify(row.value));
        }
      } catch { /* abaikan */ }
    }
  } catch (e: any) {
    console.warn('Gagal memuat data bersama dari database:', e?.message || e);
  }
}
