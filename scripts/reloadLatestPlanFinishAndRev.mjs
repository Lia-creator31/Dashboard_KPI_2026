/**
 * Standalone script untuk me-reload ulang `rev`, `end_date` (Plan Finish), dan `release`
 * pada tabel `job_cards` di Supabase dengan mengambil baris URUTAN TERAKHIR
 * dari Google Sheet Drawing Control apabila ada nomor drawing yang sama lebih dari 1.
 *
 * Cara pakai:
 *   node scripts/reloadLatestPlanFinishAndRev.mjs --dry-run   (cek perubahan tanpa update DB)
 *   node scripts/reloadLatestPlanFinishAndRev.mjs             (langsung update ke Supabase)
 */

import fs from 'node:fs';
import path from 'node:path';
import https from 'node:https';
import http from 'node:http';
import { fileURLToPath } from 'node:url';
import * as XLSX from 'xlsx';
import { createClient } from '@supabase/supabase-js';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const rootDir = path.resolve(__dirname, '..');

function loadEnvFile() {
  const envPath = path.join(rootDir, '.env');
  const env = { ...process.env };
  if (fs.existsSync(envPath)) {
    const raw = fs.readFileSync(envPath, 'utf8');
    raw.split(/\r?\n/).forEach((line) => {
      const m = line.match(/^\s*([A-Za-z0-9_]+)\s*=\s*(.*)\s*$/);
      if (!m) return;
      let val = m[2].trim();
      if ((val.startsWith('"') && val.endsWith('"')) || (val.startsWith("'") && val.endsWith("'"))) {
        val = val.slice(1, -1);
      }
      if (!env[m[1]]) env[m[1]] = val;
    });
  }
  return env;
}

const env = loadEnvFile();
const SUPABASE_URL = env.VITE_SUPABASE_URL;
const SUPABASE_ANON_KEY = env.VITE_SUPABASE_ANON_KEY;
const DRY_RUN = process.argv.includes('--dry-run');

if (!SUPABASE_URL || !SUPABASE_ANON_KEY) {
  console.error('Error: VITE_SUPABASE_URL / VITE_SUPABASE_ANON_KEY tidak ditemukan di .env');
  process.exit(1);
}

const supabase = createClient(SUPABASE_URL, SUPABASE_ANON_KEY);

const GOOGLE_DRIVE_SHEETS = [
  { id: '19qiMBb1b7qmeRXkFNTbh-eKtVEKDUTgshloa116HQ48', projectKey: 'W000308', title: 'LPD UAE USED (W000308)', aliases: ['LPD UAE'] },
  { id: '1OLxSphh-jiqmUGIHE9QSXkRCVfwoVhkRsyP3InRzAgk', projectKey: 'W000304', title: 'FRIGATE 140 M (W000304-305)', aliases: ['W000304-305'] },
  { id: '1OLxSphh-jiqmUGIHE9QSXkRCVfwoVhkRsyP3InRzAgk', projectKey: 'W000305', title: 'FRIGATE 140 M (W000304-305)', aliases: ['W000304-305'] },
  { id: '1CBL96MejQnswfg_sLIkwkK9K594S9hDWoSGDBIeIBNo', projectKey: 'M000313', title: 'GEOMARIN V (M000313)', aliases: ['GEOMARIN V', 'GEOMARIN'] },
  { id: '16rrjyU60BmzRIYFL3I1WRLkw_AfJPUwi8vZiJx2LYCg', projectKey: 'W000314', title: 'KSR 20 M ALU (W000314)', aliases: ['KSR 20 M ALU', 'KSR 20 M'] },
  { id: '1l0ZoTCctHrmkruIkC4Gk1NtoqsugMVGABrsf3yb6PHo', projectKey: 'KSOT', title: 'KSOT (A26AOP01)', aliases: ['A26AOP01', 'A26A0P01'] },
  { id: '1uv2D4ECJ0z-NWP8byzXTkkM17MKD6f0r-RCtKjpG5Hs', projectKey: 'M000312', title: 'PENGAWASAN & PELAYANAN PULAU (M000312)', aliases: [] },
  { id: '1ea2z7gEfavWoxZp9nBTc19A2PSq_GjkXP11tKvpAMfo', projectKey: 'W000306', title: 'LD PN 124 M. (W000306-307)', aliases: ['W000306-307'] },
  { id: '1ea2z7gEfavWoxZp9nBTc19A2PSq_GjkXP11tKvpAMfo', projectKey: 'W000307', title: 'LD PN 124 M. (W000306-307)', aliases: ['W000306-307'] },
  { id: '1eTO-dvVd3psdP4mFQc2ZQW_Z-lyooCb2TVjR4mYTbDw', projectKey: 'W000311', title: 'KSSR 18 M (W000311)', aliases: ['KSSR 18 M'] },
  { id: '1jGNHh9HhSrPlEv7JZvtW8ToMU2ADrT0yE87tk9E53zY', projectKey: 'LCU', title: 'LCU LD PN 124 M (JW1 - JW2)', aliases: ['JW1', 'JW2', 'JW1 - JW2', 'LCU LD PN 124 M'] },
  { id: '1XsrklFhcUkjgfEjuT4jDRWx6Uufsj8Jt', projectKey: 'FFBNW', title: 'FFBNW FRIGATE 140 M (WFFBNW)', aliases: ['WFFBNW', 'WFFBNW1', 'WFFBNW2'] },
];

const cleanAlnum = (s) => String(s || '').toLowerCase().replace(/[^a-z0-9]/g, '').trim();

const INDO_MONTH_MAP = {
  jan: '01', januari: '01', january: '01',
  feb: '02', februari: '02', february: '02',
  mar: '03', maret: '03', march: '03',
  apr: '04', april: '04',
  mei: '05', may: '05',
  jun: '06', juni: '06', june: '06',
  jul: '07', juli: '07', july: '07',
  agu: '08', ags: '08', agustus: '08', aug: '08', august: '08',
  sep: '09', sept: '09', september: '09',
  okt: '10', oktober: '10', oct: '10', october: '10',
  nov: '11', november: '11',
  des: '12', desember: '12', dec: '12', december: '12',
};

function parseDate(raw) {
  if (raw === null || raw === undefined || raw === '') return '';
  if (typeof raw === 'number' && raw > 20000 && raw < 80000) {
    const d = new Date(Math.round((raw - 25569) * 86400 * 1000));
    if (!isNaN(d.getTime())) {
      const p = (n) => String(n).padStart(2, '0');
      return `${d.getUTCFullYear()}-${p(d.getUTCMonth() + 1)}-${p(d.getUTCDate())}`;
    }
  }
  const s = String(raw).trim();
  if (!s || s === '-' || s.toLowerCase() === 'nan') return '';
  const iso = s.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
  if (iso) return `${iso[1]}-${iso[2].padStart(2, '0')}-${iso[3].padStart(2, '0')}`;
  const dmy = s.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{2,4})/);
  if (dmy) {
    let y = dmy[3];
    if (y.length === 2) y = '20' + y;
    const p1 = Number(dmy[1]);
    const p2 = Number(dmy[2]);
    if (p2 > 12 && p1 <= 12) return `${y}-${String(p1).padStart(2, '0')}-${String(p2).padStart(2, '0')}`;
    return `${y}-${String(p2).padStart(2, '0')}-${String(p1).padStart(2, '0')}`;
  }
  const monMatch = s.match(/^(\d{1,2})[\s\-/.]([A-Za-z]{3,9})[\s\-/.](\d{2,4})/);
  if (monMatch) {
    const d = monMatch[1].padStart(2, '0');
    const mon = INDO_MONTH_MAP[monMatch[2].toLowerCase()] || INDO_MONTH_MAP[monMatch[2].slice(0, 3).toLowerCase()];
    let y = monMatch[3];
    if (y.length === 2) y = '20' + y;
    if (mon) return `${y}-${mon}-${d}`;
  }
  return '';
}

function findSheetForProject(projectStr, descStr) {
  const hay = `${projectStr || ''} ${descStr || ''}`.toUpperCase();
  const cleanProj = cleanAlnum(projectStr);
  for (const s of GOOGLE_DRIVE_SHEETS) {
    if (cleanAlnum(s.projectKey) === cleanProj) return s;
    if (cleanAlnum(s.title) === cleanProj) return s;
    if ((s.aliases || []).some((a) => cleanAlnum(a) === cleanProj)) return s;
  }
  for (const s of GOOGLE_DRIVE_SHEETS) {
    if (hay.includes(s.projectKey.toUpperCase())) return s;
    if ((s.aliases || []).some((a) => hay.includes(a.toUpperCase()))) return s;
  }
  return null;
}

function parseDrawingControlRows(rawRows) {
  if (!rawRows || rawRows.length === 0) return [];
  let headerIdx = -1, cNo = -1, cName = -1, cRev = -1, cFinish = -1, cPlanFinish = -1;
  for (let r = 0; r < Math.min(25, rawRows.length); r++) {
    const row = (rawRows[r] || []).map((v) => String(v ?? '').trim().toLowerCase());
    const nIdx = row.findIndex((c) => c === 'no dwg' || c === 'no. dwg' || c === 'drawing number' || c.includes('no dwg'));
    const nmIdx = row.findIndex((c) => c === 'drawing name' || c === 'nama gambar' || c.includes('drawing name'));
    if (nIdx !== -1 || nmIdx !== -1) {
      headerIdx = r;
      cNo = nIdx;
      cName = nmIdx;
      cRev = row.findIndex((c) => c === 'rev' || c === 'revisi' || c.startsWith('rev'));
      cFinish = row.findIndex((c) => (c.includes('finish') || c.includes('release')) && !c.includes('plan'));
      cPlanFinish = row.findIndex((c) => c.includes('plan') && c.includes('finish'));
      break;
    }
  }
  if (headerIdx === -1) return [];
  const out = [];
  for (let r = headerIdx + 1; r < rawRows.length; r++) {
    const row = rawRows[r];
    if (!row) continue;
    const noDwg = cNo !== -1 ? String(row[cNo] ?? '').trim() : '';
    const drawingName = cName !== -1 ? String(row[cName] ?? '').trim() : '';
    if (!noDwg && !drawingName) continue;
    out.push({
      noDwg,
      drawingName,
      rev: cRev !== -1 && String(row[cRev] ?? '').trim() !== '' ? String(row[cRev]).trim() : '0',
      finishDate: cFinish !== -1 ? parseDate(row[cFinish]) : '',
      planFinish: cPlanFinish !== -1 ? parseDate(row[cPlanFinish]) : '',
    });
  }
  return out;
}

const sheetCache = new Map();

async function fetchSheetRows(sheetId) {
  if (!sheetId) return [];
  if (sheetCache.has(sheetId)) return sheetCache.get(sheetId);

  try {
    const xlsxRes = await fetch(`https://docs.google.com/spreadsheets/d/${sheetId}/export?format=xlsx`);
    if (xlsxRes.ok) {
      const buf = await xlsxRes.arrayBuffer();
      const b = new Uint8Array(buf.slice(0, 4));
      if (b[0] === 80 && b[1] === 75 && b[2] === 3 && b[3] === 4) {
        const wb = XLSX.read(buf, { type: 'array' });
        const orderedNames = [...wb.SheetNames].sort((a, bName) => {
          const score = (n) => (n.toLowerCase().includes('draw') && n.toLowerCase().includes('control') ? 0 : 1);
          return score(a) - score(bName);
        });
        let best = [];
        for (const sName of orderedNames) {
          const raw = XLSX.utils.sheet_to_json(wb.Sheets[sName], { header: 1, defval: '' });
          const parsed = parseDrawingControlRows(raw);
          if (parsed.length > best.length) best = parsed;
        }
        if (best.length > 0) {
          sheetCache.set(sheetId, best);
          return best;
        }
      }
    }
  } catch {}

  try {
    const csvRes = await fetch(`https://docs.google.com/spreadsheets/d/${sheetId}/gviz/tq?tqx=out:csv`);
    if (csvRes.ok) {
      const text = await csvRes.text();
      const wb = XLSX.read(text, { type: 'string' });
      const raw = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, defval: '' });
      const parsed = parseDrawingControlRows(raw);
      sheetCache.set(sheetId, parsed);
      return parsed;
    }
  } catch {}

  sheetCache.set(sheetId, []);
  return [];
}

function splitTaskName(taskName) {
  const s = String(taskName || '').trim();
  const m = s.match(/^([A-Z]{1,4}\d{2,}[A-Z0-9.]*)\s*[-–—:]\s*(.+)$/i);
  if (m) return { noDwg: m[1].trim(), drawingName: m[2].trim() };
  return { noDwg: '', drawingName: s };
}

function sleep(ms) {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

function patchViaNodeHttp(id, payload) {
  return new Promise((resolve, reject) => {
    const base = SUPABASE_URL.replace(/\/+$/, '');
    const targetUrl = new URL(`${base}/rest/v1/job_cards?id=eq.${encodeURIComponent(id)}`);
    const body = JSON.stringify(payload);
    const lib = targetUrl.protocol === 'http:' ? http : https;

    const req = lib.request(
      targetUrl,
      {
        method: 'PATCH',
        headers: {
          apikey: SUPABASE_ANON_KEY,
          Authorization: `Bearer ${SUPABASE_ANON_KEY}`,
          'Content-Type': 'application/json',
          'Content-Length': Buffer.byteLength(body),
          Prefer: 'return=minimal',
        },
      },
      (res) => {
        let respText = '';
        res.on('data', (chunk) => {
          respText += chunk;
        });
        res.on('end', () => {
          if (res.statusCode >= 200 && res.statusCode < 300) {
            resolve();
          } else {
            reject(new Error(`HTTP ${res.statusCode}: ${respText || res.statusMessage}`));
          }
        });
      }
    );

    req.on('error', (err) => reject(err));
    req.write(body);
    req.end();
  });
}

async function updateJobCard(id, updatePayload) {
  let lastError = null;
  for (let attempt = 1; attempt <= 2; attempt++) {
    const { error } = await supabase.from('job_cards').update(updatePayload).eq('id', id);
    if (!error) return;
    lastError = error;
    if (!String(error.message || '').toLowerCase().includes('fetch failed')) {
      throw new Error(error.message);
    }
    await sleep(150 * attempt);
  }

  // Fallback ke node:https jika fetch() di WebContainer/Bolt gagal untuk PATCH
  try {
    await patchViaNodeHttp(id, updatePayload);
  } catch (httpErr) {
    const causeMsg = httpErr?.cause?.message || httpErr?.code || httpErr?.message || lastError?.message;
    throw new Error(causeMsg);
  }
}

async function main() {
  console.log(DRY_RUN ? '[DRY RUN] Mengecek job_cards vs Drawing Control...' : 'Memuat job_cards dari Supabase...');
  const jobCards = [];
  for (let from = 0; ; from += 1000) {
    const { data, error } = await supabase.from('job_cards').select('*').range(from, from + 999);
    if (error) throw error;
    jobCards.push(...(data || []));
    if (!data || data.length < 1000) break;
  }
  console.log(`Total job_cards terbaca: ${jobCards.length}`);

  let updatedCount = 0;
  let skippedCount = 0;

  for (const row of jobCards) {
    const typeLower = String(row.type || 'Drawing').trim().toLowerCase();
    if (typeLower !== 'drawing') {
      skippedCount++;
      continue;
    }

    const sheetCfg = findSheetForProject(row.project || row.project_code, row.task_name);
    if (!sheetCfg || !sheetCfg.id) {
      skippedCount++;
      continue;
    }

    const dcRows = await fetchSheetRows(sheetCfg.id);
    if (dcRows.length === 0) {
      skippedCount++;
      continue;
    }

    const parts = splitTaskName(row.task_name);
    const cNo = cleanAlnum(parts.noDwg);
    const cName = cleanAlnum(parts.drawingName);

    let matches = cNo ? dcRows.filter((r) => cleanAlnum(r.noDwg) === cNo) : [];
    if (matches.length === 0 && cName) {
      matches = dcRows.filter((r) => cleanAlnum(r.drawingName) === cName);
    }
    if (matches.length === 0) {
      skippedCount++;
      continue;
    }

    // Ambil urutan paling akhir untuk Rev, Plan Finish, dan Release
    const lastMatch = matches[matches.length - 1];
    const reversedMatches = [...matches].reverse();
    const latestPlanFinish = (reversedMatches.find((r) => r.planFinish) || lastMatch).planFinish || '';
    const latestRev = lastMatch.rev || '0';
    const latestRelease = lastMatch.finishDate || '';

    const updatePayload = {};
    if (latestRev && String(row.rev || '0').trim() !== latestRev) {
      updatePayload.rev = latestRev;
    }
    if (latestPlanFinish && String(row.end_date || '').trim() !== latestPlanFinish) {
      updatePayload.end_date = latestPlanFinish;
    }
    if (latestRelease && String(row.release || '').trim() !== latestRelease) {
      updatePayload.release = latestRelease;
    }

    if (Object.keys(updatePayload).length === 0) {
      continue;
    }

    if (DRY_RUN) {
      console.log(`[DRY RUN] ${row.kode_jc || row.id} (${row.task_name}):`, updatePayload);
      updatedCount++;
    } else {
      try {
        await updateJobCard(row.id, updatePayload);
        updatedCount++;
      } catch (err) {
        console.warn(`Gagal update ${row.id}:`, err?.message || err);
      }
    }
  }

  console.log(`Selesai! ${DRY_RUN ? 'Akan diupdate' : 'Berhasil diupdate'}: ${updatedCount} jobcard. Dilewati: ${skippedCount}.`);
}

main().catch((err) => {
  console.error('Error:', err);
  process.exit(1);
});
