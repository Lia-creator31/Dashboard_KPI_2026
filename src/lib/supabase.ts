// Frontend client wrapper replacing Supabase with local PHP/MySQL + Storage API

const API_BASE = 'http://localhost/kpi_api';

class LocalQueryBuilder {
  table: string;
  selectCols: string = '*';
  filters: Record<string, any> = {};
  rangeStart: number | null = null;
  rangeEnd: number | null = null;
  orderCol: string | null = null;
  orderDir: string = 'asc';

  constructor(table: string) {
    this.table = table;
  }

  select(cols: string = '*') {
    this.selectCols = cols;
    return this;
  }

  eq(col: string, val: any) {
    this.filters[col] = val;
    return this;
  }

  order(col: string, opts?: { ascending?: boolean }) {
    this.orderCol = col;
    this.orderDir = opts && opts.ascending === false ? 'desc' : 'asc';
    return this;
  }

  range(start: number, end: number) {
    this.rangeStart = start;
    this.rangeEnd = end;
    return this;
  }

  single() {
    this.singleWasCalled = true;
    return this;
  }

  async then(resolve: any, reject: any) {
    try {
      const queryParams = new URLSearchParams({ table: this.table, select: this.selectCols });
      if (this.rangeStart !== null && this.rangeEnd !== null) {
        queryParams.append('range_start', String(this.rangeStart));
        queryParams.append('range_end', String(this.rangeEnd));
      }
      if (this.orderCol) {
        queryParams.append('order_col', this.orderCol);
        queryParams.append('order_dir', this.orderDir);
      }
      for (const [k, v] of Object.entries(this.filters)) {
        queryParams.append(k, String(v));
      }

      const res = await fetch(`${API_BASE}/rest.php?${queryParams.toString()}`);
      const json = await res.json();
      if (json.error) {
        resolve({ data: null, error: { message: json.error } });
      } else {
        const data = json.data;
        resolve({ data: Array.isArray(data) && data.length === 1 && this.singleWasCalled ? data[0] : data, error: null });
      }
    } catch (e: any) {
      resolve({ data: null, error: { message: e.message || String(e) } });
    }
  }

  singleWasCalled = false;
}

class LocalSupabaseTable {
  tableName: string;
  constructor(name: string) {
    this.tableName = name;
  }

  select(cols: string = '*') {
    const q = new LocalQueryBuilder(this.tableName);
    return q.select(cols);
  }

  insert(payload: any) {
    // Wrap payload and select method in a LocalInsertBuilder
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
  selectCols: string | null = null;
  singleRequested = false;

  constructor(table: string, payload: any) {
    this.table = table;
    this.payload = payload;
  }

  select(cols: string = '*') {
    this.selectCols = cols;
    return this;
  }

  single() {
    this.singleRequested = true;
    return this;
  }

  async then(resolve: any, reject: any) {
    try {
      // The API expects raw JSON body, and returns [{ id }] or [id]
      const rows = Array.isArray(this.payload) ? this.payload : [this.payload];
      const res = await fetch(`${API_BASE}/rest.php?table=${this.table}`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(rows)
      });
      const json = await res.json();
      if (json.error) {
        resolve({ data: null, error: { message: json.error } });
      } else {
        // Return array of inserted ids
        const ids = json.data; // e.g. [{id: x}]
        let data = ids;
        if (this.singleRequested) data = ids[0] ? ids[0].id : ids[0];
        // if selectCols specified, we might want to return specific fields, 
        // but for simplicity, return all or just id
        resolve({ data, error: null });
      }
    } catch (e: any) {
      resolve({ data: null, error: { message: e.message } });
    }
  }
}

class LocalUpdateBuilder {
  table: string;
  payload: any;
  filters: Record<string, any> = {};

  constructor(table: string, payload: any) {
    this.table = table;
    this.payload = payload;
  }

  eq(col: string, val: any) {
    this.filters[col] = val;
    return this;
  }

  async then(resolve: any) {
    try {
      const queryParams = new URLSearchParams({ table: this.table });
      for (const [k, v] of Object.entries(this.filters)) {
        queryParams.append(k, String(v));
      }
      const res = await fetch(`${API_BASE}/rest.php?${queryParams.toString()}`, {
        method: 'PATCH',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(this.payload)
      });
      const json = await res.json();
      resolve({ data: json.data || null, error: json.error ? { message: json.error } : null });
    } catch (e: any) {
      resolve({ data: null, error: { message: e.message } });
    }
  }
}

class LocalDeleteBuilder {
  table: string;
  filters: Record<string, any> = {};

  constructor(table: string) {
    this.table = table;
  }

  eq(col: string, val: any) {
    this.filters[col] = val;
    return this;
  }

  in(col: string, vals: any[]) {
    this.filters[col] = vals.join(',');
    return this;
  }

  async then(resolve: any) {
    try {
      const queryParams = new URLSearchParams({ table: this.table });
      for (const [k, v] of Object.entries(this.filters)) {
        queryParams.append(k, String(v));
      }
      const res = await fetch(`${API_BASE}/rest.php?${queryParams.toString()}`, {
        method: 'DELETE'
      });
      const json = await res.json();
      resolve({ data: null, error: json.error ? { message: json.error } : null });
    } catch (e: any) {
      resolve({ data: null, error: { message: e.message } });
    }
  }
}

class LocalKvTable {
  async select(cols: string = '*') {
    try {
      const res = await fetch(`${API_BASE}/kv.php?action=get_kv`);
      const json = await res.json();
      return { data: json.data || [], error: json.error ? { message: json.error } : null };
    } catch (e: any) {
      return { data: [], error: { message: e.message } };
    }
  }

  async upsert(row: { key: string; value: any; updated_at?: string }) {
    try {
      const res = await fetch(`${API_BASE}/kv.php?action=set_kv`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(row)
      });
      const json = await res.json();
      return { error: json.error ? { message: json.error } : null };
    } catch (e: any) {
      return { error: { message: e.message } };
    }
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
            const res = await fetch(`${API_BASE}/storage.php?action=download&bucket=${encodeURIComponent(bucketName)}&path=${encodeURIComponent(filePath)}`);
            if (!res.ok) {
              return { data: null, error: { message: 'File not found' } };
            }
            const blob = await res.blob();
            return { data: blob, error: null };
          } catch (e: any) {
            return { data: null, error: { message: e.message } };
          }
        },
        async upload(filePath: string, fileData: any) {
          try {
            const formData = new FormData();
            formData.append('bucket', bucketName);
            formData.append('path', filePath);
            formData.append('file', fileData);

            const res = await fetch(`${API_BASE}/storage.php?action=upload`, {
              method: 'POST',
              body: formData
            });
            const json = await res.json();
            return { data: json, error: json.error ? { message: json.error } : null };
          } catch (e: any) {
            return { data: null, error: { message: e.message } };
          }
        }
      };
    }
  },
  removeChannel(_channel: any) {}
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
