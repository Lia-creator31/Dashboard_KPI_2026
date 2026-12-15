import * as XLSX from 'xlsx';
import { supabase } from './supabase';
import { findDrawingProjectInDescription } from './projectCandidates';

const MASTER_BUCKET = 'master-files';
const HOUR_PLANNER_FILE = 'hourplanner.json';

function cleanText(t: string): string {
  return String(t || '').toLowerCase().replace(/[^a-z0-9]/g, '').trim();
}

function parseNumber(v: any): number {
  if (typeof v === 'number') return isNaN(v) ? 0 : v;
  const s = String(v ?? '').trim().replace('%', '').replace(',', '.');
  const n = parseFloat(s);
  return isNaN(n) ? 0 : n;
}

const normNameToken = (t: string) =>
  t.replace(/ch/g, 'h').replace(/(.)\1+/g, '$1').replace(/^mu/, 'mo').replace(/y$/, 'i').replace(/q/g, 'k');

const nameTokens = (name: string): string[] =>
  String(name || '').toLowerCase().split(/[^a-z]+/).filter(Boolean).map(normNameToken);

export function sameNameFuzzy(a: string, b: string): boolean {
  const ta = nameTokens(a), tb = nameTokens(b);
  if (!ta.length || !tb.length) return false;
  const [short, long] = ta.length <= tb.length ? [ta, tb] : [tb, ta];
  if (short.length === 1 && long.length > 1) {
    return short[0].length >= 3 && long.includes(short[0]);
  }
  const used = new Set<number>();
  for (const x of short) {
    let idx = -1;
    for (let i = 0; i < long.length; i++) {
      if (!used.has(i) && long[i] === x) { idx = i; break; }
    }
    if (idx < 0 && !(x.length === 1 && short.length === 1)) {
      for (let i = 0; i < long.length; i++) {
        if (!used.has(i) && (long[i].startsWith(x) || x.startsWith(long[i]))) { idx = i; break; }
      }
    }
    if (idx < 0) return false;
    used.add(idx);
  }
  return true;
}

function splitUserCell(raw: any): string {
  const s = String(raw ?? '').trim();
  const m = s.match(/^(\d[\d\s]*?)\s*-\s*(.+)$/);
  return m ? m[2].trim() : s;
}

function extractProjectCodeFromCell(raw: any): string {
  const s = String(raw ?? '').trim();
  if (!s || s === '-' || s.toLowerCase() === 'nan') return '';
  return (s.split(/[\s-]+/)[0] || s).trim().toUpperCase();
}

function extractProjectFromDesc(desc: string): string {
  if (!desc) return '';
  const known = findDrawingProjectInDescription(desc);
  if (known) return known;
  const m = desc.match(/\b([A-Z]\d{4,}[A-Z0-9]*)\b/);
  if (m) return m[1];
  const first = desc.split(/[\s\-–—]+/)[0] || '';
  return /[A-Z].*\d/.test(first) && first.length >= 4 ? first.toUpperCase() : '';
}

function normalizeDateStr(v: any): string {
  if (v === null || v === undefined || v === '') return '';
  if (typeof v === 'number' && v > 20000 && v < 80000) {
    const d = new Date(Math.round((v - 25569) * 86400 * 1000));
    if (!isNaN(d.getTime())) {
      const p = (n: number) => String(n).padStart(2, '0');
      return `${d.getUTCFullYear()}-${p(d.getUTCMonth() + 1)}-${p(d.getUTCDate())}`;
    }
  }
  const s = String(v).trim();
  const iso = s.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
  if (iso) return `${iso[1]}-${iso[2].padStart(2, '0')}-${iso[3].padStart(2, '0')}`;
  const dmy = s.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})/);
  if (dmy) return `${dmy[3]}-${dmy[2].padStart(2, '0')}-${dmy[1].padStart(2, '0')}`;
  return '';
}

interface RealisasiSyncRow {
  nama: string;
  project: string;
  jobcard: string;
  taskName: string;
  woDesc: string;
  noJobcard: boolean;
  plannedHour?: number;
}

function parsePlannedHourCell(v: any): number | undefined {
  if (v === null || v === undefined || v === '') return undefined;
  if (typeof v === 'number') return isNaN(v) ? undefined : v;
  const s = String(v).trim();
  if (!s || s === '-' || s.toLowerCase() === 'nan') return undefined;
  const hm = s.match(/^(\d+)\s*:\s*(\d{1,2})(?::\d{1,2})?$/);
  if (hm) return parseInt(hm[1], 10) + parseInt(hm[2], 10) / 60;
  const n = parseFloat(s.replace(',', '.'));
  return isNaN(n) ? undefined : n;
}

function parseRealisasiSyncRows(wb: XLSX.WorkBook | null): RealisasiSyncRow[] {
  const out: RealisasiSyncRow[] = [];
  if (!wb) return out;
  wb.SheetNames.forEach(sheetName => {
    const sheet = wb.Sheets[sheetName];
    if (!sheet) return;
    const rows: any[][] = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });
    if (!rows.length) return;
    let headerIdx = -1, cName = -1, cProj = -1, cJc = -1, cEff = -1, cOt = -1, cTask = -1, cDwgCtrl = -1, cWoPlan = -1;
    for (let r = 0; r < Math.min(10, rows.length); r++) {
      const h = (rows[r] || []).map(v => String(v).replace(/\s*\/\s*/g, '/').replace(/\s+/g, ' ').trim().toLowerCase());
      const jcExact = h.findIndex(c => c === 'work order/job card/display name' || c === 'job card/display name' || c === 'jobcard/display name');
      const jc = jcExact !== -1 ? jcExact : h.findIndex(c => c.includes('jobcard') && !c.includes('task') && !c.includes('state') && !c.includes('drawing'));
      const ef = h.findIndex(c => c.includes('effective'));
      const ot = h.findIndex(c => c.includes('overtime'));
      if (jc !== -1 && (ef !== -1 || ot !== -1)) {
        headerIdx = r; cJc = jc; cEff = ef; cOt = ot;
        cName = h.findIndex(c => c === 'employee/name' || c === 'nama' || c === 'name' || c === 'user' || c === 'employee' || c === 'pegawai');
        cProj = h.findIndex(c => c === 'project/code' || c === 'project' || c === 'proyek');
        cTask = h.findIndex(c => c === 'work order/description' || c === 'jobcard/task name' || c === 'description' || c === 'deskripsi' || c === 'task name');
        cDwgCtrl = h.findIndex(c => c === 'jobcard/drawing control' || c === 'work order/job card/drawing control' || c === 'job card/drawing control' || c === 'drawing control');
        const woPlanExact = h.findIndex(c =>
          c === 'work order/hour planned' ||
          c === 'work order/hours planned' ||
          c === 'work order/planned hour' ||
          c === 'work order/planned hours' ||
          c === 'wo/hour planned'
        );
        cWoPlan = woPlanExact !== -1
          ? woPlanExact
          : h.findIndex(c => c.includes('work order/') && c.includes('hour') && c.includes('plan'));
        break;
      }
    }
    if (headerIdx === -1 || cName === -1) return;
    const hRow = (rows[headerIdx] || []).map(v => String(v).replace(/\s*\/\s*/g, '/').replace(/\s+/g, ' ').trim().toLowerCase());
    const cWoDesc = hRow.findIndex(c => c === 'work order/description' || c === 'wo/description' || c === 'description');

    for (let r = headerIdx + 1; r < rows.length; r++) {
      const row = rows[r];
      if (!row) continue;
      const nama = splitUserCell(row[cName]);
      if (!nama) continue;
      const jcRaw = String(row[cJc] ?? '').trim();
      const woDesc = (cWoDesc !== -1 ? String(row[cWoDesc] ?? '').trim() : '') ||
                     (cTask !== -1 ? String(row[cTask] ?? '').trim() : '');
      const plannedHour = cWoPlan !== -1 ? parsePlannedHourCell(row[cWoPlan]) : undefined;
      const isEmptyJc = !jcRaw || jcRaw.toLowerCase() === 'nan' || jcRaw.toLowerCase().includes('jobcard');
      if (isEmptyJc) {
        const proj = cProj !== -1 ? extractProjectCodeFromCell(row[cProj]) : '';
        if (!woDesc) continue;
        out.push({ nama, project: proj, jobcard: '', taskName: woDesc, woDesc, noJobcard: true, plannedHour });
        continue;
      }
      out.push({
        nama,
        project: cProj !== -1 ? extractProjectCodeFromCell(row[cProj]) : '',
        jobcard: jcRaw.replace(/\s+/g, ' ').toUpperCase(),
        taskName: (cDwgCtrl !== -1 ? String(row[cDwgCtrl] ?? '').trim() : '') || woDesc,
        woDesc,
        noJobcard: false,
        plannedHour,
      });
    }
  });
  return out;
}

export interface SyncMemberInput {
  nama: string;
  biro: string;
  status: string;
}

let inFlightSync: Promise<number> | null = null;
let lastSyncHash = '';

export async function syncRealisasiToJobCards(params: {
  realisasiWorkbook: XLSX.WorkBook | null;
  members: SyncMemberInput[];
  hourPlannerMap?: Record<string, { hour: number; start?: string; end?: string }>;
}): Promise<number> {
  const { realisasiWorkbook, members } = params;
  if (!realisasiWorkbook || !members || members.length === 0) return 0;

  const organicMembers = members.filter(m => !String(m.status || '').toLowerCase().includes('outsourcing'));
  if (organicMembers.length === 0) return 0;

  const syncHash = `${realisasiWorkbook.SheetNames.join(',')}|${organicMembers.length}`;
  if (inFlightSync) return inFlightSync;
  if (lastSyncHash === syncHash) return 0;

  inFlightSync = (async () => {
    try {
      const realRows = parseRealisasiSyncRows(realisasiWorkbook);
      if (realRows.length === 0) {
        lastSyncHash = syncHash;
        return 0;
      }

      let hourPlanner = params.hourPlannerMap || {};
      if (Object.keys(hourPlanner).length === 0) {
        try {
          const { data, error } = await supabase.storage.from(MASTER_BUCKET).download(HOUR_PLANNER_FILE);
          if (!error && data) {
            const parsed = JSON.parse(await data.text());
            if (parsed && typeof parsed === 'object') hourPlanner = parsed;
          }
        } catch {}
      }

      const existingRows: any[] = [];
      for (let from = 0; ; from += 1000) {
        const res = await supabase
          .from('job_cards')
          .select('id, pic, personil_name, kode_jc, project, task_name')
          .range(from, from + 999);
        if (res.error) return 0;
        existingRows.push(...(res.data || []));
        if (!res.data || res.data.length < 1000) break;
      }

      const memberByKey = new Map<string, SyncMemberInput>(organicMembers.map(m => [cleanText(m.nama), m]));
      const outsourcingSet = new Set(
        members.filter(m => String(m.status || '').toLowerCase().includes('outsourcing')).map(m => cleanText(m.nama))
      );
      const resolveMember = (rawName: string): SyncMemberInput | null => {
        const k = cleanText(rawName);
        if (!k || outsourcingSet.has(k)) return null;
        const direct = memberByKey.get(k);
        if (direct) return direct;
        const cands = organicMembers.filter(m => sameNameFuzzy(m.nama, rawName));
        return cands.length === 1 ? cands[0] : null;
      };

      const existingJcKeys = new Set<string>();
      const existingNoJcKeys = new Set<string>();
      existingRows.forEach(row => {
        const rawPic = String(row.pic || row.personil_name || '').trim();
        const m = resolveMember(rawPic);
        const picName = m ? m.nama : rawPic;
        const jc = String(row.kode_jc || '').trim();
        if (jc) {
          existingJcKeys.add(`${cleanText(picName)}|${cleanText(jc)}`);
        } else {
          const nk = `${cleanText(picName)}|${cleanText(row.project || '')}|${cleanText(String(row.task_name || '').slice(0, 60))}`;
          existingNoJcKeys.add(nk);
        }
      });

      const toInsertMap = new Map<string, {
        biro: string;
        pic: string;
        project: string;
        taskName: string;
        startDate: string;
        endDate: string;
        plannedJo: string;
        kodeJc: string;
        rev: string;
      }>();

      const maxWoPlannedByJc = new Map<string, number>();
      realRows.filter(r => !r.noJobcard && r.plannedHour !== undefined && r.plannedHour > 0).forEach(r => {
        const jcKey = cleanText(r.jobcard);
        const cur = maxWoPlannedByJc.get(jcKey) ?? 0;
        if (r.plannedHour! > cur) maxWoPlannedByJc.set(jcKey, r.plannedHour!);
      });

      realRows.filter(r => !r.noJobcard).forEach(r => {
        const m = resolveMember(r.nama);
        if (!m) return;
        const jcKey = cleanText(r.jobcard);
        const k = `${cleanText(m.nama)}|${jcKey}`;
        if (existingJcKeys.has(k) || toInsertMap.has(k)) return;
        const hp = hourPlanner[jcKey];
        const woPlan = maxWoPlannedByJc.get(jcKey);
        const finalPlanHour = woPlan !== undefined ? woPlan : hp?.hour;
        const revMatch = (r.taskName || '').match(/(?:^|[\s_-])R(?:EV)?\.?\s*(\d{1,2})(?:$|[\s_-])/i);
        toInsertMap.set(k, {
          biro: m.biro || 'Tanpa Biro',
          pic: m.nama,
          project: r.project || '-',
          taskName: r.taskName || '-',
          startDate: normalizeDateStr(hp?.start),
          endDate: normalizeDateStr(hp?.end),
          plannedJo: finalPlanHour ? String(Math.round(finalPlanHour * 100) / 100) : '',
          kodeJc: r.jobcard,
          rev: revMatch ? String(parseInt(revMatch[1], 10)) : '0',
        });
      });

      realRows.filter(r => r.noJobcard && r.woDesc).forEach(r => {
        const m = resolveMember(r.nama);
        if (!m) return;
        const isCorp = (r.project || '').toUpperCase().startsWith('CORP');
        const derived = isCorp ? extractProjectFromDesc(r.woDesc) : '';
        const effectiveProj = derived || r.project || '-';
        const descKey = cleanText(r.woDesc.slice(0, 60));
        const nk = `${cleanText(m.nama)}|${cleanText(effectiveProj)}|${descKey}`;
        if (existingNoJcKeys.has(nk) || toInsertMap.has(`nojc|${nk}`)) return;
        toInsertMap.set(`nojc|${nk}`, {
          biro: m.biro || 'Tanpa Biro',
          pic: m.nama,
          project: effectiveProj,
          taskName: r.woDesc,
          startDate: '',
          endDate: '',
          plannedJo: '',
          kodeJc: '',
          rev: '0',
        });
      });

      const items = Array.from(toInsertMap.values());
      if (items.length === 0) {
        lastSyncHash = syncHash;
        return 0;
      }

      const { data: biroList } = await supabase.from('biros').select('id, name');
      if (!biroList || biroList.length === 0) return 0;

      const resolveBiroId = (biroName: string) => {
        const target = cleanText(biroName || '');
        const exact = biroList.find(b => cleanText(b.name) === target);
        if (exact) return exact.id;
        const partial = biroList.find(b => {
          const bn = cleanText(b.name);
          return bn && target && (bn.includes(target) || target.includes(bn));
        });
        return partial ? partial.id : biroList[0].id;
      };

      let totalInserted = 0;
      for (let i = 0; i < items.length; i += 40) {
        const batch = items.slice(i, i + 40);
        const payloads: any[] = batch.map(item => ({
          biro_id: resolveBiroId(item.biro),
          biro_name: item.biro,
          personil_name: item.pic,
          pic: item.pic,
          project_code: item.project,
          project: item.project,
          task_name: item.taskName,
          start_date: item.startDate,
          end_date: item.endDate,
          jo: item.plannedJo,
          kode_jc: item.kodeJc,
          status: 'approved',
          rev: item.rev,
          release: '',
          type: 'Drawing',
        }));

        let { data: inserted, error: insErr } = await supabase.from('job_cards').insert(payloads).select('id');
        if (insErr) {
          const msg = `${insErr.message || ''} ${(insErr as any).details || ''}`.toLowerCase();
          const cleaned = payloads.map(p => {
            const cp = { ...p };
            if (msg.includes('rev')) delete cp.rev;
            if (msg.includes('release')) delete cp.release;
            if (msg.includes('type')) delete cp.type;
            return cp;
          });
          const retry = await supabase.from('job_cards').insert(cleaned).select('id');
          inserted = retry.data;
        }
        if (inserted) totalInserted += inserted.length;
      }

      lastSyncHash = syncHash;
      return totalInserted;
    } catch (err) {
      console.warn('Sinkronisasi Realisasi JO ke job_cards gagal:', err);
      return 0;
    } finally {
      inFlightSync = null;
    }
  })();

  return inFlightSync;
}
