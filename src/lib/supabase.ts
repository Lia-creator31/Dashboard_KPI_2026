// Frontend client wrapper replacing Supabase with local PHP/MySQL + Storage API
//
// Semua komunikasi database lewat api.php (REST ringan di atas PDO/MySQL).
// API_BASE bisa diatur lewat VITE_XAMPP_API_URL (relatif atau absolut).
// Jika absolut memakai localhost/127.0.0.1, host otomatis diganti dengan host
// yang dipakai browser (agar user LAN tidak tertuju ke mesin sendiri).

const RAW_API_URL = (import.meta.env.VITE_XAMPP_API_URL as string | undefined)?.trim();

function resolveApiUrl(raw?: string): string {
  if (raw) {
    if (/^https?:\/\//i.test(raw)) {
      try {
        const url = new URL(raw, window.location.href);
        if (url.hostname === 'localhost' || url.hostname === '127.0.0.1') {
          url.hostname = window.location.hostname;
          url.port = '';
        }
        return url.toString().replace(/\/$/, '');
      } catch {
        return raw;
      }
    }

    // Path relatif (mis. /dashboard_kpi/api.php) dipakai apa adanya;
    // saat dev server (bukan port 80/443) arahkan ke host mesin server.
    const path = raw.startsWith('/') ? raw : `/${raw}`;
    if (typeof window !== 'undefined') {
      const devPort = window.location.port && !['80', '443'].includes(window.location.port);
      if (devPort) return `${window.location.protocol}//${window.location.hostname}${path}`;
    }
    return path;
  }

  // Default: api.php di folder aplikasi (deploy /dashboard_kpi/).
  return `${window.location.origin}/dashboard_kpi/api.php`;
}

const API_BASE = resolveApiUrl(RAW_API_URL);

type QueryFilter = { column: string; op: 'eq' | 'in'; value: any };
type QueryOrder = { column: string; ascending: boolean };

function postApi(payload: Record<string, any>): Promise<any> {
  return fetch(API_BASE, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(payload),
  }).then(async (res) => {
    const json = await res.json().catch(() => null);
    if (!res.ok || !json) {
      const message = json?.error?.message || `HTTP ${res.status}`;
      return { data: null, error: { message } };
    }
    if (json.error) return { data: null, error: { message: json.error.message || 'Error API' } };
    return { data: json.data ?? null, error: null };
  });
}

function normalizeSingle(data: any, single: boolean): any {
  if (!single) return data;
  if (Array.isArray(data)) return data[0] ?? null;
  return data ?? null;
}

class LocalQueryBuilder {
  table: string;
  selectCols: string = '*';
  filters: QueryFilter[] = [];
  orders: QueryOrder[] = [];
  rangeVal: { from: number; to: number } | null = null;
  isSingle: boolean = false;

  constructor(table: string) {
    this.table = table;
  }

  select(cols: string = '*') {
    this.selectCols = cols;
    return this;
  }

  eq(col: string, val: any) {
    this.filters.push({ column: col, op: 'eq', value: val });
    return this;
  }

  in(col: string, vals: any[]) {
    this.filters.push({ column: col, op: 'in', value: vals });
    return this;
  }

  order(col: string, opts?: { ascending?: boolean }) {
    this.orders.push({ column: col, ascending: opts?.ascending !== false });
    return this;
  }

  range(from: number, to: number) {
    this.rangeVal = { from, to };
    return this;
  }

  single() {
    this.isSingle = true;
    return this;
  }

  async then(resolve: any, _reject?: any) {
    const result = await postApi({
      table: this.table,
      action: 'select',
      select: this.selectCols,
      filters: this.filters,
      orders: this.orders,
      range: this.rangeVal,
      single: this.isSingle,
    });
    resolve({ data: normalizeSingle(result.data, this.isSingle), error: result.error });
  }
}

class LocalSupabaseTable {
  tableName: string;

  constructor(name: string) {
    this.tableName = name;
  }

  select(cols: string = '*') {
    return new LocalQueryBuilder(this.tableName).select(cols);
  }

  insert(payload: any) {
    return new LocalInsertBuilder(this.tableName, payload);
  }

  update(payload: any) {
    return new LocalUpdateBuilder(this.tableName, payload);
  }

  delete() {
    return new LocalDeleteBuilder(this.tableName);
  }
}

class LocalInsertBuilder {
  table: string;
  payload: any;
  singleRequested = false;

  constructor(table: string, payload: any) {
    this.table = table;
    this.payload = payload;
  }

  select(_cols: string = '*') {
    return this;
  }

  single() {
    this.singleRequested = true;
    return this;
  }

  async then(resolve: any, _reject?: any) {
    const rows = Array.isArray(this.payload) ? this.payload : [this.payload];
    const result = await postApi({
      table: this.table,
      action: 'insert',
      payload: rows,
      single: this.singleRequested,
    });
    resolve({ data: normalizeSingle(result.data, this.singleRequested), error: result.error });
  }
}

class LocalUpdateBuilder {
  table: string;
  payload: any;
  filters: QueryFilter[] = [];
  singleRequested = false;

  constructor(table: string, payload: any) {
    this.table = table;
    this.payload = payload;
  }

  eq(col: string, val: any) {
    this.filters.push({ column: col, op: 'eq', value: val });
    return this;
  }

  in(col: string, vals: any[]) {
    this.filters.push({ column: col, op: 'in', value: vals });
    return this;
  }

  single() {
    this.singleRequested = true;
    return this;
  }

  async then(resolve: any, _reject?: any) {
    const result = await postApi({
      table: this.table,
      action: 'update',
      payload: this.payload,
      filters: this.filters,
      single: this.singleRequested,
    });
    resolve({ data: normalizeSingle(result.data, this.singleRequested), error: result.error });
  }
}

class LocalDeleteBuilder {
  table: string;
  filters: QueryFilter[] = [];

  constructor(table: string) {
    this.table = table;
  }

  eq(col: string, val: any) {
    this.filters.push({ column: col, op: 'eq', value: val });
    return this;
  }

  in(col: string, vals: any[]) {
    this.filters.push({ column: col, op: 'in', value: vals });
    return this;
  }

  async then(resolve: any, _reject?: any) {
    const result = await postApi({
      table: this.table,
      action: 'delete',
      filters: this.filters,
    });
    resolve({ data: null, error: result.error });
  }
}

function parseStoredValue(raw: any): any {
  if (typeof raw !== 'string') return raw;
  try {
    return JSON.parse(raw);
  } catch {
    return raw;
  }
}

class LocalKvTable {
  async select(cols: string = '*') {
    const result = await postApi({
      table: 'app_kv',
      action: 'select',
      select: cols,
      filters: [],
      orders: [],
      range: null,
      single: false,
    });
    if (result.error) return result;
    const rows = (result.data ?? []) as any[];
    return {
      data: rows.map((row) => (row && typeof row === 'object' ? { ...row, value: parseStoredValue(row.value) } : row)),
      error: null,
    };
  }

  async upsert(row: { key: string; value: any; updated_at?: string }) {
    const storedValue = JSON.stringify(row.value);
    const lookup = await postApi({
      table: 'app_kv',
      action: 'select',
      select: 'key',
      filters: [{ column: 'key', op: 'eq', value: row.key }],
      orders: [],
      range: null,
      single: true,
    });
    if (lookup.error) return { error: lookup.error };

    if (lookup.data !== null && lookup.data !== undefined) {
      const result = await postApi({
        table: 'app_kv',
        action: 'update',
        payload: { value: storedValue },
        filters: [{ column: 'key', op: 'eq', value: row.key }],
        single: false,
      });
      return { error: result.error };
    }

    const result = await postApi({
      table: 'app_kv',
      action: 'insert',
      payload: [{ key: row.key, value: storedValue }],
      single: false,
    });
    return { error: result.error };
  }
}

export const supabase = {
  from(tableName: string) {
    if (tableName === 'app_kv') {
      return new LocalKvTable() as any;
    }
    return new LocalSupabaseTable(tableName);
  },
  storage: {
    from(bucketName: string) {
      return {
        async download(filePath: string) {
          try {
            const sep = API_BASE.includes('?') ? '&' : '?';
            const url = `${API_BASE}${sep}mode=storage_download&bucket=${encodeURIComponent(bucketName)}&path=${encodeURIComponent(filePath)}&_t=${Date.now()}`;
            const res = await fetch(url);
            if (!res.ok) {
              return { data: null, error: { message: `File ${filePath} tidak ditemukan di server (${res.status})` } };
            }
            const blob = await res.blob();
            return { data: blob, error: null };
          } catch (e: any) {
            return { data: null, error: { message: e.message || String(e) } };
          }
        },
        async upload(filePath: string, fileData: any) {
          try {
            const sep = API_BASE.includes('?') ? '&' : '?';
            const url = `${API_BASE}${sep}mode=storage_upload&bucket=${encodeURIComponent(bucketName)}&path=${encodeURIComponent(filePath)}`;
            const res = await fetch(url, { method: 'POST', body: fileData });
            const json = await res.json().catch(() => null);
            if (!res.ok || !json || json.error) {
              return { data: null, error: { message: json?.error?.message || `Upload gagal (${res.status})` } };
            }
            return { data: json.data ?? json, error: null };
          } catch (e: any) {
            return { data: null, error: { message: e.message || String(e) } };
          }
        },
      };
    },
  },
  removeChannel(_channel: any) {},
};

export interface JobCard {
  id: string;
  biro_id: string;
  biro_name: string;
  personil_name: string;
  project: string;
  task_name: string;
  start_date: string;
  end_date: string;
  pic: string;
  jo: string;
  kode_jc: string;
  status: string;
  created_at: string;
  rev?: string;
  release?: string;
  release_finish?: string;
  type?: string;
  score?: number | null;
  is_excluded?: boolean;
  exclude_comment?: string;
  hold_score?: number | null;
}