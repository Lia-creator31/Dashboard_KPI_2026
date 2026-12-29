import React, { useState, useEffect, useCallback, useMemo } from 'react';
import * as XLSX from 'xlsx';
import jsPDF from 'jspdf';
import autoTable from 'jspdf-autotable';
import { supabase } from '../lib/supabase';
import { UserSession } from '../App';
import { departmentsData } from '../data';

import { projectCandidates, dedupeRows, resolveDrawingProject, findDrawingProjectInDescription, GOOGLE_DRIVE_SHEETS, findMatchingDriveSheet, ALL_DRIVE_PROJECT_KEYS, isCorpProject, fetchDrawingControlRowsForProject, DrawingControlRow, parseDrawingControlDate, calculateRealJoFromReleaseFinish, TASK_TYPE_OPTIONS } from '../lib/projectCandidates';
import { Building2, ArrowLeft, ChevronRight, RefreshCw, Users, Layers, ArrowUpDown, FileSpreadsheet, FileText, Clock, X, Pencil, Check, Lock, Unlock } from 'lucide-react';
import { projectCandidates, dedupeRows, resolveDrawingProject, findDrawingProjectInDescription, GOOGLE_DRIVE_SHEETS, findMatchingDriveSheet, ALL_DRIVE_PROJECT_KEYS, isCorpProject, fetchDrawingControlRowsForProject, DrawingControlRow, parseDrawingControlDate, calculateRealJoFromReleaseFinish, TASK_TYPE_OPTIONS, findCorpDrawingRelease } from '../lib/projectCandidates';
import { Building2, ArrowLeft, ChevronRight, RefreshCw, Users, Layers, ArrowUpDown, FileSpreadsheet, FileText, Clock, X, Pencil, Check, Lock } from 'lucide-react';
import { getAllTimesheetData, getPersonMonthlyTimesheet, TIMESHEET_STORAGE_KEY, loadTimesheetFromDatabase, MONTH_ORDER, MonthTimesheetData } from '../lib/timesheetAccomplishment';

interface KpiDashboardPageProps {
  user: UserSession;
  onLogout: () => void;
  onBack?: () => void;
}

/* ============================================================
   PENGATURAN ATURAN HITUNG (ubah di sini bila aturan berubah)
   ============================================================ */
const WEIGHT_A = 0.5;                 // bobot Efisiensi JO (50%)
const WEIGHT_B = 0.5;                 // bobot Release Drawing (50% - semua revisi)
const CAP_EFFICIENCY = Infinity;      // tanpa batas: A tampil apa adanya
const A_ONLY_FROM_RELEASED = false;   // false = A tetap dihitung walau drawing belum release
const A_ONLY_REV0 = false;            // true = jam kerja hanya dari drawing Rev.0
const REQUIRE_JOBCARD_CODE = true;    // jobcard tanpa kode (Menunggu Planner) belum valid
const COUNT_DRAFT_TIMESHEET = false;  // timesheet Draft tidak dihitung sebagai Real JO
const PARTIAL_KPI = false;            // true = bila hanya A atau B ada, KPI memakai komponen yang ada
const INCLUDE_REALISASI_JOBCARDS = true; // true = Jobcard yang hanya ada di file Realisasi JO (belum diinput lewat Form) ikut tampil sebagai penugasan
const HOUR_PLANNER_FILE = 'hourplanner.json';

const MASTER_BUCKET = 'master-files';
const OTHER_DEPT_ID = '__other__';
const FINAL_LOCK_FILE = 'kpi_final_lock.json';
const FINAL_LOCK_STORAGE_KEY = 'kpi_final_lock_v1';
const KABIRO_LOCKS_FILE = 'kpi_kabiro_locks.json';
const KABIRO_LOCKS_STORAGE_KEY = 'kpi_kabiro_locks_v1';

interface KabiroLockEntry {
  isLocked: boolean;
  biroName?: string;
  lockedBy: string;
  lockedNip: string;
  lockedAt: string;
}
type KabiroLocksMap = Record<string, KabiroLockEntry>;
let isSyncingKpiCardsToDb = false;

interface JobCardRow {
  id: string;
  biro: string;
  pic: string;
  project: string;
  taskName: string;
  startDate: string;
  endDate: string;
  plannedJo: number;
  kodeJc: string;
  rev: string;
  release: string;
  releaseFinish?: string;
  realJo: number;
  typeDrawing?: string;
  score?: number | null;     // nilai score (0-130) untuk type selain Drawing, diisi oleh masing-masing Kabiro
  isExcluded?: boolean;      // true = status HOLD (tombol merah), efisiensi JO memakai holdScore × TS
  excludeComment?: string;   // alasan hold jobcard
  holdScore?: number | null; // nilai progress/score (0-130) saat jobcard di-Hold
  fromRealisasi?: boolean;   // true = diambil dari file Realisasi JO (tidak ada di job_cards)
  noJobcardDesc?: boolean;   // true = baris tanpa kode jobcard, deskripsi dari WO/Description
}

// Anggota organik dari master IM4 (dipakai agar semua anggota biro tampil walau belum punya job card)
interface MemberRow {
  nama: string;
  nip?: string;
  biro: string;
  dept: string;
}

interface MonthlyEfisiensiDetail {
  month: string;
  planReleaseScore: number;   // Nilai klasifikasi Plan Finish vs Release (%)
  regAcc: number | null;      // % timesheet tidak overtime
  otAcc: number | null;       // % timesheet overtime
  tsScore: number | null;     // Ts (%) = ((Tidak OT + OT) / 2)
  finalScore: number;         // Nilai Pertama% x Ts%
  drawingFinalScore: number | null;     // Hasil Efisiensi JO khusus Drawing
  nonDrawingFinalScore: number | null;  // Hasil Efisiensi JO khusus Non Drawing
  cardCount: number;
  releaseDrawingPct: number | null;
  releaseDrawingReleased: number;
  releaseDrawingTotal: number;
  nonReleaseDrawingPct: number | null;
  nonReleaseDrawingReleased: number;
  nonReleaseDrawingTotal: number;
}

interface PersonScore {
  name: string;
  biro: string;
  cards: JobCardRow[];
  a: number | null;
  b: number | null;
  kpi: number | null;
  targetRev0: number;
  onTimeRev0: number;
  pendingCount: number;
  releaseDrawingPct: number | null;
  releaseDrawingReleased: number;
  releaseDrawingTotal: number;
  nonReleaseDrawingPct: number | null;
  nonReleaseDrawingReleased: number;
  nonReleaseDrawingTotal: number;
  monthlyEfisiensi: MonthlyEfisiensiDetail[];
  efisiensiDrawingPct: number | null;
  efisiensiDrawingCount: number;
  efisiensiNonDrawingPct: number | null;
  efisiensiNonDrawingCount: number;
  efisiensiCardDetails: {
    id: string;
    kodeJc: string;
    type: string;
    isDrawing: boolean;
    project: string;
    taskName: string;
    month: string;
    plannedJo: number;
    realJo: number;
    releaseDate: string;
    isHeld: boolean;
    baseScore: number | null;
    tsScore: number | null;
    finalScore: number | null;
  }[];
<<<<<<< HEAD
=======
  releaseCardDetails: {
    id: string;
    kodeJc: string;
    type: string;
    isDrawing: boolean;
    project: string;
    taskName: string;
    month: string;
    endDate: string;
    rev: string;
    releaseDate: string;
    score: number | null;
    isReleased: boolean;
  }[];
>>>>>>> main
}

interface BiroScore {
  id: string;
  name: string;
  persons: PersonScore[];
  kpi: number | null;
  a: number | null;
  b: number | null;
  scored: number;
}

interface DeptScore {
  id: string;
  name: string;
  biros: BiroScore[];
  kpi: number | null;
  a: number | null;
  b: number | null;
  personCount: number;
  scored: number;
}

interface ProjectScore {
  project: string;
  persons: PersonScore[];
  kpi: number | null;
  a: number | null;
  b: number | null;
  scored: number;
  total: number;
  released: number;
}

/* ============================ Helper ============================ */
function cleanText(str: string): string {
  return (str || '').toLowerCase().replace(/[^a-z0-9]/g, '').trim();
}

// Sama dengan logika di KabiroPage
function isBiroMatch(biro1: string, biro2: string): boolean {
  const b1 = (biro1 || '').toLowerCase().replace('&', ' dan ').trim();
  const b2 = (biro2 || '').toLowerCase().replace('&', ' dan ').trim();
  if (!b1 || !b2) return false;
  if (b1 === b2) return true;
  if (b1.includes('pengembangan') && b2.includes('pengembangan')) return true;
  if ((b1.includes('kapal selam') || b1.includes('submarine') || b1.includes('scorpne')) && (b2.includes('kapal selam') || b2.includes('submarine') || b2.includes('scorpne'))) return true;
  if (b1.includes('non kapal') && b2.includes('non kapal')) return true;
  if ((b1.includes('kapal permukaan') || b1.includes('surface')) && (b2.includes('kapal permukaan') || b2.includes('surface'))) return true;
  const c1 = cleanText(b1.replace(/biro|departemen|dept|divisi|dan/gi, ''));
  const c2 = cleanText(b2.replace(/biro|departemen|dept|divisi|dan/gi, ''));
  if (c1 && c2) return c1 === c2 || c1.includes(c2) || c2.includes(c1);
  return false;
}

function normalizeDate(val: any): string {
  if (!val) return '';
  const s = String(val).trim();
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) return s.slice(0, 10);
  const m = s.match(/^(\d{2})-(\d{2})-(\d{4})$/);
  if (m) return `${m[3]}-${m[2]}-${m[1]}`;
  return '';
}

function formatDisplayDate(val: any): string {
  const iso = normalizeDate(val);
  if (!iso) return '-';
  const [y, m, d] = iso.split('-');
  return `${d}-${m}-${y}`;
}

function getLocalMap(key: string): Record<string, any> {
  try { return JSON.parse(localStorage.getItem(key) || '{}'); } catch { return {}; }
}

function saveLocalRelease(id: string, val: string) {
  try {
    const map = JSON.parse(localStorage.getItem('task_release_map') || '{}');
    map[id] = val;
    localStorage.setItem('task_release_map', JSON.stringify(map));
  } catch {}
}

/* ===== Sinkronisasi Release Drawing otomatis dari Google Drive ===== */
const parseDriveDate = parseDrawingControlDate;

function isKnownDriveProject(projectCode: string): boolean {
  if (findMatchingDriveSheet(projectCode)) return true;
  const cands = projectCandidates(projectCode);
  if (!cands.length) cands.push(projectCode);
  return cands.some(c => !!findMatchingDriveSheet(c));
}

async function fetchDrawingRowsFor(projectCode: string): Promise<DrawingControlRow[]> {
  return fetchDrawingControlRowsForProject(projectCode);
}

function normalizeDrawingSpacing(desc: string): string {
  return (desc || '')
    .replace(/(\b[A-Z]{1,4}\d{2,}[A-Z0-9]*)\s*\.\s*([A-Z0-9]+)/gi, '$1.$2')
    .replace(/\s+/g, ' ')
    .trim();
}

function extractDrawingNumber(desc: string): string {
  let s = normalizeDrawingSpacing(desc);
  s = s.replace(/^R(?:EV)?\.?\s*\d{0,2}\s*[-\s_:]\s*/i, '');
  // Hilangkan kode proyek di awal deskripsi (mis. "W000314 - E25291.01100_ R0_..." atau "KCR60M - E25291.01100...") agar yang terambil adalah nomor gambarnya
  s = s.replace(/^[WM]\d{4,6}\s*[-–—_:/]\s*/i, '');
  s = s.replace(/^(?:KSOT|LCU|W?FFBNW\d*)\s*[-–—_:/]\s*/i, '');
  s = s.replace(/^[A-Z]{2,12}\d{0,6}\s*[-–—_:/]\s*(?=[A-Z]{1,4}\d{2,}[A-Z0-9]*\.)/i, '');
  s = s.replace(/^R(?:EV)?\.?\s*\d{0,2}\s*[-\s_:]\s*/i, '');
  // Prioritaskan nomor gambar berformat titik (mis. E25291.01100, EC123C.6) di mana pun posisinya
  const mDot = s.match(/\b[A-Z]{1,4}\d{2,}[A-Z0-9]*(?:\.[A-Z0-9]+)+/i);
  if (mDot) return mDot[0].toUpperCase();
  const m = s.match(/^[A-Z]{1,4}\d{3,}[A-Z0-9]*(?:\.[A-Z0-9]+)*/i);
  if (m) return m[0].toUpperCase();
  const first = s.split(/\s+-\s+|\s+|_/)[0] || '';
  return /\d/.test(first) && first.length >= 4 ? first.toUpperCase() : '';
}

const drawingKey = (v: string) => cleanText(extractDrawingNumber(v) || v);

function findReleaseInRows(rows: DrawingControlRow[], taskName: string, rev: string | number): string {
  if (!rows || rows.length === 0 || !taskName) return '';
  const wanted = drawingKey(taskName);
  // Hilangkan kode proyek di awal deskripsi (mis. "M000313 - Bonjean Table" -> "Bonjean Table") untuk pencocokan nama gambar
  const strippedTask = (taskName || '')
    .replace(/^[WM]\d{4,6}\s*[-–—_:/]\s*/i, '')
    .replace(/^[A-Z0-9]{2,12}(?:-[A-Z0-9]{2,8})?\s*[-–—_:/]\s*/i, '')
    .trim();
  const cleanTarget = cleanText(taskName);
  const cleanStripped = cleanText(strippedTask);
  if (!wanted && !cleanTarget) return '';
  const toNum = (v: any) => { const n = parseInt(String(v ?? '').replace(/[^0-9]/g, ''), 10); return isNaN(n) ? 0 : n; };
  const wantRev = toNum(rev);
  const hit = rows.find(r => {
    if (toNum(r.rev) !== wantRev) return false;
    if (!/^\d{4}-\d{2}-\d{2}$/.test(parseDriveDate(r.finishDate))) return false;
    const rKey = drawingKey(r.noDwg);
    if (wanted && rKey && rKey === wanted) return true;
    const cDwg = cleanText(r.noDwg);
    if (cDwg && cDwg.length >= 5 && cleanTarget.includes(cDwg)) return true;
    // Cadangan: jika di deskripsi tertulis Nama Gambar (mis. "M000313 - Bonjean Table"), cocokkan dengan kolom DRAWING NAME
    const cName = cleanText(r.drawingName);
    if (cName && cName.length >= 5 && (cName === cleanStripped || cleanTarget.includes(cName) || (cleanStripped.length >= 5 && cName.includes(cleanStripped)))) return true;
    return false;
  });
  return hit ? parseDriveDate(hit.finishDate) : '';
}

function parseNumber(val: any): number {
  if (val === null || val === undefined || val === '') return 0;
  if (typeof val === 'number') return isNaN(val) ? 0 : val;
  const n = parseFloat(String(val).trim().replace('%', '').replace(',', '.'));
  return isNaN(n) ? 0 : n;
}

function avg(values: (number | null)[]): number | null {
  const v = values.filter((x): x is number => x !== null);
  return v.length ? v.reduce((s, x) => s + x, 0) / v.length : null;
}

function getCategory(score: number | null): { label: string; color: string } {
  if (score === null) return { label: 'Belum Lengkap', color: '#64748b' };
  if (score >= 90) return { label: 'Excellent', color: '#34d399' };
  if (score >= 80) return { label: 'Good', color: '#4cc2ff' };
  if (score >= 70) return { label: 'Fair', color: '#fbbf24' };
  return { label: 'Poor', color: '#fb7185' };
}

const fmt = (v: number | null, digits = 1) => (v === null ? '—' : v.toFixed(digits).replace(/\.0$/, ''));

function findTimesheetStateCols(headers: any[]): { cState: number; cTsState: number } {
  const hn = (headers || []).map(v =>
    String(v ?? '').replace(/\s*\/\s*/g, '/').replace(/\s+/g, ' ').trim().toLowerCase()
  );
  return {
    cState: hn.findIndex(c => c === 'state'),
    cTsState: hn.findIndex(c => c === 'project timesheet/state' || c === 'timesheet/state'),
  };
}

function isAllowedTimesheetRowState(row: any[], cState: number, cTsState: number): boolean {
  if (cState === -1 && cTsState === -1) return true;
  const vals: string[] = [];
  if (cState !== -1) {
    const v = String(row[cState] ?? '').trim().toLowerCase();
    if (v && v !== 'nan') vals.push(v);
  }
  if (cTsState !== -1) {
    const v = String(row[cTsState] ?? '').trim().toLowerCase();
    if (v && v !== 'nan') vals.push(v);
  }
  if (vals.length === 0) return true;
  return vals.every(s => s === 'approved' || s === 'draft');
}

/* Real JO dari file Realisasi JO.xlsx, kunci = kode jobcard */
function buildRealisasiMap(wb: XLSX.WorkBook | null): Map<string, number> {
  const map = new Map<string, number>();
  if (!wb) return map;
  wb.SheetNames.forEach(sheetName => {
    const sheet = wb.Sheets[sheetName]; if (!sheet) return;
    const rows: any[][] = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });
    if (!rows.length) return;
    let headerIdx = -1, jcCol = -1, effCol = -1, otCol = -1, cState = -1, cTsState = -1;
    for (let r = 0; r < Math.min(5, rows.length); r++) {
      const row = (rows[r] || []).map(v => String(v).trim().toLowerCase());
      let j = row.findIndex(c => c === 'work order/job card/display name' || c === 'job card/display name' || c === 'jobcard/display name');
      if (j === -1) j = row.findIndex(c => c.includes('jobcard') && !c.includes('task') && !c.includes('state'));
      if (j === -1) j = row.findIndex(c => c.includes('jobcard'));
      const e = row.findIndex(c => c.includes('effective'));
      const o = row.findIndex(c => c.includes('overtime'));
      if (j !== -1 && (e !== -1 || o !== -1)) {
        headerIdx = r; jcCol = j; effCol = e; otCol = o;
        const stCols = findTimesheetStateCols(rows[r] || []);
        cState = stCols.cState;
        cTsState = stCols.cTsState;
        break;
      }
    }
    if (jcCol === -1) jcCol = 16;
    if (effCol === -1) effCol = 11;
    if (otCol === -1) otCol = 12;
    for (let r = Math.max(headerIdx + 1, 1); r < rows.length; r++) {
      const row = rows[r]; if (!row) continue;
      if (!isAllowedTimesheetRowState(row, cState, cTsState)) continue;
      const rawJc = String(row[jcCol] || '').trim();
      if (!rawJc || rawJc.toLowerCase() === 'nan' || rawJc.toLowerCase().includes('jobcard')) continue;
      const total = parseNumber(row[effCol]) + parseNumber(row[otCol]);
      const key = cleanText(rawJc);
      if (key) map.set(key, (map.get(key) || 0) + total);
    }
  });
  return map;
}

/* Pencocokan nama longgar (sama dengan RendalPage): "Fendy" = "Fendi", "Luqman Chakim" = "Lukman Hakim", dst. */
const normNameToken = (t: string) =>
  t.replace(/ch/g, 'h').replace(/(.)\1+/g, '$1').replace(/^mu/, 'mo').replace(/y$/, 'i').replace(/q/g, 'k');
const nameTokens = (name: string): string[] =>
  String(name || '').toLowerCase().split(/[^a-z]+/).filter(Boolean).map(normNameToken);

function sameNameFuzzy(a: string, b: string): boolean {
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

/* Baris Realisasi JO per pegawai (dipakai agar Real JO dihitung per orang walau satu kode Jobcard dipakai bersama) */
interface RealisasiRow {
  nama: string;
  project: string;
  jobcard: string;
  taskName: string;
  woDesc: string;      // Work Order/Description (selalu diisi, bahkan saat tanpa jobcard)
  noJobcard: boolean;  // true = baris ini tidak punya kode jobcard
  hours: number;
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

function parseRealisasiRows(wb: XLSX.WorkBook | null): RealisasiRow[] {
  const out: RealisasiRow[] = [];
  if (!wb) return out;
  wb.SheetNames.forEach(sheetName => {
    const sheet = wb.Sheets[sheetName]; if (!sheet) return;
    const rows: any[][] = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });
    if (!rows.length) return;
    let headerIdx = -1, cName = -1, cProj = -1, cJc = -1, cEff = -1, cOt = -1, cTask = -1, cDwgCtrl = -1;
    for (let r = 0; r < Math.min(10, rows.length); r++) {
      const h = (rows[r] || []).map(v => String(v).trim().toLowerCase());
      const jcExact = h.findIndex(c => c === 'work order/job card/display name' || c === 'job card/display name' || c === 'jobcard/display name');
      const jc = jcExact !== -1 ? jcExact : h.findIndex(c => c.includes('jobcard') && !c.includes('task') && !c.includes('state') && !c.includes('drawing'));
      const ef = h.findIndex(c => c.includes('effective'));
      const ot = h.findIndex(c => c.includes('overtime'));
      if (jc !== -1 && (ef !== -1 || ot !== -1)) {
        headerIdx = r; cJc = jc; cEff = ef; cOt = ot;
        cName = h.findIndex(c => c === 'employee/name' || c === 'nama' || c === 'name' || c === 'user' || c === 'employee' || c === 'pegawai');
        cProj = h.findIndex(c => c === 'project/code' || c === 'project' || c === 'proyek');
        cTask = h.findIndex(c => c === 'work order/description' || c === 'jobcard/task name' || c === 'description' || c === 'deskripsi' || c === 'task name');
        // Deskripsi utama: Jobcard/Drawing Control (fallback ke Work Order/Description per baris)
        cDwgCtrl = h.findIndex(c => c === 'jobcard/drawing control' || c === 'work order/job card/drawing control' || c === 'job card/drawing control' || c === 'drawing control');
        break;
      }
    }
    if (headerIdx === -1 || cName === -1) return;   // tanpa kolom nama -> tidak bisa per pegawai

    // Cari kolom Work Order/Description & State untuk filter Approved/Draft
    let cWoDesc = -1;
    let cState = -1;
    let cTsState = -1;
    if (headerIdx !== -1) {
      const h = (rows[headerIdx] || []).map(v => String(v).trim().toLowerCase());
      cWoDesc = h.findIndex(c => c === 'work order/description' || c === 'wo/description' || c === 'description');
      const stCols = findTimesheetStateCols(rows[headerIdx] || []);
      cState = stCols.cState;
      cTsState = stCols.cTsState;
    }

    // Kelompokkan jam per (nama, jobcard) untuk baris DENGAN jobcard
    // Untuk baris TANPA jobcard, kumpulkan deskripsi unik per (nama, project)
    for (let r = headerIdx + 1; r < rows.length; r++) {
      const row = rows[r]; if (!row) continue;
      if (!isAllowedTimesheetRowState(row, cState, cTsState)) continue;
      const nama = splitUserCell(row[cName]);
      if (!nama) continue;
      const jcRaw = String(row[cJc] ?? '').trim();
      const woDesc = (cWoDesc !== -1 ? String(row[cWoDesc] ?? '').trim() : '') ||
                     (cTask !== -1 ? String(row[cTask] ?? '').trim() : '');
      const isEmptyJc = !jcRaw || jcRaw.toLowerCase() === 'nan' || jcRaw.toLowerCase().includes('jobcard');
      if (isEmptyJc) {
        // Baris tanpa jobcard: rekam sebagai entri noJobcard untuk ditampilkan sebagai deskripsi
        const proj = cProj !== -1 ? extractProjectCodeFromCell(row[cProj]) : '';
        if (!woDesc) continue; // skip baris benar-benar kosong
        out.push({
          nama,
          project: proj,
          jobcard: '',
          taskName: woDesc,
          woDesc,
          noJobcard: true,
          hours: (cEff !== -1 ? Math.abs(parseNumber(row[cEff])) : 0) + (cOt !== -1 ? Math.abs(parseNumber(row[cOt])) : 0),
        });
        continue;
      }
      out.push({
        nama,
        project: cProj !== -1 ? extractProjectCodeFromCell(row[cProj]) : '',
        jobcard: jcRaw.replace(/\s+/g, ' ').toUpperCase(),
        taskName: (cDwgCtrl !== -1 ? String(row[cDwgCtrl] ?? '').trim() : '') || woDesc,
        woDesc,
        noJobcard: false,
        hours: (cEff !== -1 ? Math.abs(parseNumber(row[cEff])) : 0) + (cOt !== -1 ? Math.abs(parseNumber(row[cOt])) : 0),
      });
    }
  });
  return out;
}

/* Ekstrak kode proyek dari deskripsi CORP2026 (misal "W000314 - E25291.01100..." -> "W000314") */
function extractProjectFromDesc(desc: string): string {
  if (!desc) return '';
  const known = findDrawingProjectInDescription(desc);
  if (known) return known;
  // Cari kode proyek standar: 1 huruf + angka (M000312, W000307, E260N002, dsb.)
  const m = desc.match(/\b([A-Z]\d{4,}[A-Z0-9]*)\b/);
  if (m) return m[1];
  // Fallback: token pertama yang mengandung angka
  const first = desc.split(/[\s\-–—]+/)[0] || '';
  return /[A-Z].*\d/.test(first) && first.length >= 4 ? first.toUpperCase() : '';
}

async function loadHourPlanner(): Promise<Record<string, { hour: number; start?: string; end?: string }>> {
  try {
    const { data, error } = await supabase.storage.from(MASTER_BUCKET).download(HOUR_PLANNER_FILE);
    if (error || !data) return {};
    const parsed = JSON.parse(await data.text());
    return parsed && typeof parsed === 'object' ? parsed : {};
  } catch { return {}; }
}

/* Baca master IM4: daftar nama organik & outsourcing, plus daftar anggota organik beserta biro/departemennya
   (penanda biro/departemen berjalan, logikanya sama dengan RendalPage) */
function parseMemberNames(wb: XLSX.WorkBook | null): { organic: Set<string>; outsourcing: Set<string>; members: MemberRow[] } {
  const organic = new Set<string>();
  const outsourcing = new Set<string>();
  const members: MemberRow[] = [];
  if (!wb) return { organic, outsourcing, members };
  try {
    const preferredOrder = [
      ...wb.SheetNames.filter(s => s.toLowerCase().includes('list personil') || s.toLowerCase().includes('personil')),
      ...wb.SheetNames.filter(s => s.toLowerCase().includes('education')),
      ...wb.SheetNames,
    ];
    const uniqueSheets = Array.from(new Set(preferredOrder));
    let rows: any[][] = [];
    let headerIdx = -1;
    for (const sName of uniqueSheets) {
      const sheet = wb.Sheets[sName];
      if (!sheet) continue;
      const candRows: any[][] = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });
      for (let r = 0; r < Math.min(20, candRows.length); r++) {
        const vals = (candRows[r] || []).map(v => String(v).trim().toLowerCase());
        if (vals.includes('nama') && (vals.includes('nip') || vals.includes('status') || vals.includes('jabatan'))) {
          rows = candRows;
          headerIdx = r;
          break;
        }
      }
      if (headerIdx !== -1) break;
    }
    if (headerIdx === -1) return { organic, outsourcing, members };
    const headers = rows[headerIdx].map(v => String(v).trim().toLowerCase());
    const namaCol = headers.findIndex(h => h === 'nama');
    const nipCol = headers.findIndex(h => h === 'nip');
    const statusCol = headers.findIndex(h => h === 'status');
    const unitCol = headers.findIndex(h => h.includes('unit'));
    const jabatanCol = headers.findIndex(h => h.includes('jabatan'));
    let currentDept = '', currentBiro = '';
    const seen = new Set<string>();
    for (let r = headerIdx + 1; r < rows.length; r++) {
      const row = rows[r]; if (!row) continue;
<<<<<<< HEAD
      const nama = String(row[namaCol] || '').trim();
      if (!nama || nama.toLowerCase() === 'nan' || nama.toLowerCase() === 'nama') continue;
      const nip = nipCol !== -1 ? String(row[nipCol] ?? '').trim().replace(/\s+/g, '').replace(/\.0+$/, '') : '';
      const unit = String(row[unitCol] || '').trim();
      const jabatan = String(row[jabatanCol] || '').trim();
=======
      const nama = namaCol !== -1 ? String(row[namaCol] || '').trim() : '';
      if (!nama || nama.toLowerCase() === 'nan' || nama.toLowerCase() === 'nama') {
        const colA = String(row[0] || '').trim();
        if (/^departemen\s+/i.test(colA)) {
          currentDept = colA;
          currentBiro = `Staf ${colA}`;
        } else if (/^sekretariat\s+divisi/i.test(colA)) {
          currentDept = 'Div. Desain';
          currentBiro = 'Div. Desain';
        }
        continue;
      }
      const nip = nipCol !== -1 ? String(row[nipCol] ?? '').trim().replace(/\s+/g, '').replace(/\.0+$/, '') : '';
      const unit = unitCol !== -1 ? String(row[unitCol] || '').trim() : '';
      const jabatan = jabatanCol !== -1 ? String(row[jabatanCol] || '').trim() : '';
>>>>>>> main
      const jl = jabatan.toLowerCase();
      const hasUnit = unit !== '' && unit.toLowerCase() !== 'nan';

      if (jl.includes('kepala divisi')) {
        currentDept = 'Div. Desain';
        currentBiro = 'Div. Desain';
      } else if (jl.includes('kepala departemen') || jl.includes('kadep')) {
        currentDept = hasUnit
          ? unit
          : jabatan
              .replace(/^(plt\.?\s*)?(kepala\s+departemen|kadep)\s*/gi, 'Departemen ')
              .replace(/\s+/g, ' ')
              .trim();
        currentBiro = `Staf ${currentDept}`;
      } else if (jl.includes('kepala biro') || jl.includes('kabiro')) {
        currentBiro = jabatan.replace(/Kepala Biro/gi, 'Biro').replace(/Kabiro/gi, 'Biro').trim();
        if (hasUnit) currentDept = unit;
      }

      const status = statusCol !== -1 ? String(row[statusCol] || '').trim().toLowerCase() : '';
      const key = cleanText(nama);
      if (status.includes('outsourcing') || status.includes('alih daya')) {
        outsourcing.add(key);
      } else {
        organic.add(key);
        if (!seen.has(key)) { seen.add(key); members.push({ nama, nip, biro: currentBiro, dept: currentDept }); }
      }
    }
  } catch { /* abaikan */ }
  return { organic, outsourcing, members };
}

const KPI_CACHE_TTL_MS = 5 * 60 * 1000;
const DRIVE_SYNC_THROTTLE_MS = 10 * 60 * 1000;
const DRIVE_SYNC_KEY = 'kpi_last_drive_sync_ts';
const KPI_REALISASI_PARSER_VERSION = 2;
const KPI_MASTER_CACHE_BUST_KEY = 'kpi_master_cache_bust_ts';

let memIm4Cache: { ts: number; organic: string[]; outsourcing: string[]; members: MemberRow[] } | null = null;
let memRealisasiCache: { ts: number; version?: number; excelEntries: [string, number][]; realRows: RealisasiRow[] } | null = null;
let memHourPlannerCache: { ts: number; data: Record<string, { hour: number; start?: string; end?: string }> } | null = null;

function getMasterCacheBustTs(): number {
  try {
    return Number(localStorage.getItem(KPI_MASTER_CACHE_BUST_KEY) || '0') || 0;
  } catch {
    return 0;
  }
}

export function clearKpiMasterCaches() {
  memIm4Cache = null;
  memRealisasiCache = null;
  memHourPlannerCache = null;
  try {
    localStorage.setItem(KPI_MASTER_CACHE_BUST_KEY, String(Date.now()));
  } catch { /* abaikan */ }
  try {
    sessionStorage.removeItem('kpi_im4_parsed_v1');
    sessionStorage.removeItem('kpi_hp_v1');
    sessionStorage.removeItem('kpi_hp_v2');
    sessionStorage.removeItem('kpi_realisasi_v1');
    sessionStorage.removeItem('kpi_realisasi_v2');
    sessionStorage.removeItem(DRIVE_SYNC_KEY);
  } catch { /* abaikan */ }
}

if (typeof window !== 'undefined') {
  window.addEventListener('kpi-master-cache-clear', () => {
    memIm4Cache = null;
    memRealisasiCache = null;
    memHourPlannerCache = null;
  });
}

function readSessionCache<T>(key: string, ttlMs: number): T | null {
  try {
    const raw = sessionStorage.getItem(key);
    if (!raw) return null;
    const parsed = JSON.parse(raw);
    const bustTs = getMasterCacheBustTs();
    if (!parsed || typeof parsed.ts !== 'number' || Date.now() - parsed.ts > ttlMs || parsed.ts < bustTs) return null;
    return parsed as T;
  } catch {
    return null;
  }
}

function writeSessionCache(key: string, payload: unknown) {
  try {
    sessionStorage.setItem(key, JSON.stringify(payload));
  } catch { /* abaikan jika kuota penuh */ }
}

<<<<<<< HEAD
=======
const parentExcelGlobUrls = import.meta.glob('../*.xlsx', {
  query: '?url',
  import: 'default',
  eager: true,
}) as Record<string, string>;

>>>>>>> main
const IM4_PARSED_FILE = 'im4_parsed.json';
const REALISASI_PARSED_FILE = 'realisasi_parsed.json';

async function uploadParsedJsonToStorage(fileName: string, data: unknown) {
  try {
    const blob = new Blob([JSON.stringify(data)], { type: 'application/json' });
    await supabase.storage.from(MASTER_BUCKET).upload(fileName, blob, {
      upsert: true,
      contentType: 'application/json',
    });
  } catch { /* abaikan jika gagal simpan cache bersama */ }
}

async function downloadParsedJsonFromStorage<T>(fileName: string): Promise<T | null> {
  try {
    const { data, error } = await supabase.storage.from(MASTER_BUCKET).download(fileName);
    if (error || !data) return null;
    return JSON.parse(await data.text()) as T;
  } catch {
    return null;
  }
}

async function loadIm4MembersCached(force = false): Promise<{ organic: Set<string>; outsourcing: Set<string>; members: MemberRow[] }> {
  const now = Date.now();
  const bustTs = getMasterCacheBustTs();
  if (!force && memIm4Cache && now - memIm4Cache.ts < KPI_CACHE_TTL_MS && memIm4Cache.ts >= bustTs) {
    return {
      organic: new Set(memIm4Cache.organic),
      outsourcing: new Set(memIm4Cache.outsourcing),
      members: memIm4Cache.members,
    };
  }
  if (!force) {
    const sc = readSessionCache<{ ts: number; organic: string[]; outsourcing: string[]; members: MemberRow[] }>('kpi_im4_parsed_v1', KPI_CACHE_TTL_MS);
    if (sc && sc.organic.length > 0) {
      memIm4Cache = sc;
      return { organic: new Set(sc.organic), outsourcing: new Set(sc.outsourcing), members: sc.members };
    }
    const remote = await downloadParsedJsonFromStorage<{ organic: string[]; outsourcing: string[]; members: MemberRow[] }>(IM4_PARSED_FILE);
    if (remote && Array.isArray(remote.organic) && remote.organic.length > 0) {
      const entry = { ts: now, organic: remote.organic, outsourcing: remote.outsourcing || [], members: remote.members || [] };
      memIm4Cache = entry;
      writeSessionCache('kpi_im4_parsed_v1', entry);
      return { organic: new Set(entry.organic), outsourcing: new Set(entry.outsourcing), members: entry.members };
    }
  }
  const wb = await loadIm4Workbook();
  const parsed = parseMemberNames(wb);
  if (parsed.organic.size > 0) {
    const entry = { ts: now, organic: Array.from(parsed.organic), outsourcing: Array.from(parsed.outsourcing), members: parsed.members };
    memIm4Cache = entry;
    writeSessionCache('kpi_im4_parsed_v1', entry);
    uploadParsedJsonToStorage(IM4_PARSED_FILE, { organic: entry.organic, outsourcing: entry.outsourcing, members: entry.members });
  }
  return parsed;
}

async function loadHourPlannerCached(force = false): Promise<Record<string, { hour: number; start?: string; end?: string }>> {
  const now = Date.now();
  const bustTs = getMasterCacheBustTs();
  if (!force && memHourPlannerCache && now - memHourPlannerCache.ts < KPI_CACHE_TTL_MS && memHourPlannerCache.ts >= bustTs) {
    return memHourPlannerCache.data;
  }
  if (!force) {
    const sc = readSessionCache<{ ts: number; data: Record<string, { hour: number; start?: string; end?: string }> }>('kpi_hp_v2', KPI_CACHE_TTL_MS);
    if (sc && sc.data) {
      memHourPlannerCache = sc;
      return sc.data;
    }
  }
  const data = await loadHourPlanner();
  const entry = { ts: now, data };
  memHourPlannerCache = entry;
  writeSessionCache('kpi_hp_v2', entry);
  return data;
}

async function loadRealisasiCached(force = false): Promise<{ excelMap: Map<string, number>; realRows: RealisasiRow[] }> {
  const now = Date.now();
  const bustTs = getMasterCacheBustTs();
  if (
    !force &&
    memRealisasiCache &&
    memRealisasiCache.version === KPI_REALISASI_PARSER_VERSION &&
    now - memRealisasiCache.ts < KPI_CACHE_TTL_MS &&
    memRealisasiCache.ts >= bustTs
  ) {
    return { excelMap: new Map(memRealisasiCache.excelEntries), realRows: memRealisasiCache.realRows };
  }
  if (!force) {
    const sc = readSessionCache<{ ts: number; version?: number; excelEntries: [string, number][]; realRows: RealisasiRow[] }>('kpi_realisasi_v2', KPI_CACHE_TTL_MS);
    if (sc && sc.version === KPI_REALISASI_PARSER_VERSION && Array.isArray(sc.excelEntries) && Array.isArray(sc.realRows)) {
      memRealisasiCache = sc;
      return { excelMap: new Map(sc.excelEntries), realRows: sc.realRows };
    }
    const remote = await downloadParsedJsonFromStorage<{ invalidated?: boolean; version?: number; ts?: number; excelEntries: [string, number][]; realRows: RealisasiRow[] }>(REALISASI_PARSED_FILE);
    if (
      remote &&
      !remote.invalidated &&
      remote.version === KPI_REALISASI_PARSER_VERSION &&
      (!remote.ts || remote.ts >= bustTs) &&
      Array.isArray(remote.excelEntries) &&
      Array.isArray(remote.realRows)
    ) {
      const entry = { ts: now, version: KPI_REALISASI_PARSER_VERSION, excelEntries: remote.excelEntries, realRows: remote.realRows };
      memRealisasiCache = entry;
      writeSessionCache('kpi_realisasi_v2', entry);
      return { excelMap: new Map(entry.excelEntries), realRows: entry.realRows };
    }
  }
  const wbRes = await supabase.storage.from(MASTER_BUCKET).download('realisasi.xlsx');
  let excelMap = new Map<string, number>();
  let realRows: RealisasiRow[] = [];
  if (!wbRes.error && wbRes.data) {
    try {
      const realWb = XLSX.read(await wbRes.data.arrayBuffer(), { type: 'array' });
      excelMap = buildRealisasiMap(realWb);
      realRows = parseRealisasiRows(realWb);
      const entry = { ts: now, version: KPI_REALISASI_PARSER_VERSION, excelEntries: Array.from(excelMap.entries()), realRows };
      memRealisasiCache = entry;
      writeSessionCache('kpi_realisasi_v2', entry);
      uploadParsedJsonToStorage(REALISASI_PARSED_FILE, {
        version: KPI_REALISASI_PARSER_VERSION,
        ts: now,
        excelEntries: entry.excelEntries,
        realRows: entry.realRows,
      });
    } catch { /* abaikan */ }
  }
  return { excelMap, realRows };
}

async function loadIm4Workbook(): Promise<XLSX.WorkBook | null> {
  try {
    const { data, error } = await supabase.storage.from(MASTER_BUCKET).download('im4.xlsx');
    if (error) {
      console.error('Gagal download im4.xlsx dari Supabase Storage:', error);
    } else if (data) {
      const buf = await data.arrayBuffer();
      const wb = XLSX.read(buf, { type: 'array' });
      if (wb && wb.SheetNames.length > 0) return wb;
      console.warn('im4.xlsx terunduh tetapi tidak memiliki sheet.');
    }
  } catch (err) {
    console.error('Exception saat download im4.xlsx:', err);
  }
  const fallbackUrls: string[] = [];
  Object.entries(parentExcelGlobUrls).forEach(([path, url]) => {
    const p = path.toLowerCase();
    if (p.includes('im4') || p.includes('drawing') || p.includes('akses')) fallbackUrls.push(url);
  });
  fallbackUrls.push('/AKSES AKUN IM4 UNTUK MENU DRAWING CONTROL (1).xlsx');
  fallbackUrls.push('./AKSES AKUN IM4 UNTUK MENU DRAWING CONTROL (1).xlsx');
  for (const p of fallbackUrls) {
    try {
      const res = await fetch(p);
      if (!res.ok) continue;
      const buf = await res.arrayBuffer();
      const b = new Uint8Array(buf.slice(0, 4));
      if (b[0] === 80 && b[1] === 75 && b[2] === 3 && b[3] === 4) return XLSX.read(buf, { type: 'array' });
    } catch { /* abaikan */ }
  }
  return null;
}

/* ====================== Perhitungan skor ====================== */
/**
 * Klasifikasi nilai Efisiensi JO berdasarkan selisih jam (x = Plan JO - Realisasi JO):
 * - Jika status HOLD -> langsung memakai nilai Progress/Score yang diisi saat Hold
 * - Jika belum ada tanggal Release (untuk Drawing) / Release Finish (untuk Non Drawing) -> null (Error)
 * - x > 0             -> y = 130%
 * - x = 0             -> y = 100%
 * - -56 <= x <= -1    -> y = 80%
 * - x <= -57          -> y = 69%
 */
function calcEfisiensiJoScore(
  plannedJo: number,
  realJo: number,
  releaseDate: string,
  isHeld?: boolean,
  holdScore?: number | null
): number | null {
  if (isHeld && typeof holdScore === 'number' && !isNaN(holdScore)) {
    return holdScore;
  }
  const rd = normalizeDate(releaseDate);
  if (!rd) return null; // Belum ada release date -> error
  if (!plannedJo || plannedJo <= 0) return null;
  const x = plannedJo - realJo;
  if (x > 0) return 130;
  if (x === 0) return 100;
  if (x >= -56) return 80;
  return 69;
}

function isoDateToMonthName(iso: string): string | null {
  const norm = normalizeDate(iso);
  if (!norm) return null;
  const m = Number(norm.slice(5, 7));
  if (!m || m < 1 || m > 12) return null;
  return MONTH_ORDER[m - 1] || null;
}

function scorePerson(
  name: string,
  biro: string,
  cards: JobCardRow[],
  timesheetAllData: Record<string, MonthTimesheetData> = {}
): PersonScore {
  const valid = cards.filter(c => !REQUIRE_JOBCARD_CODE || c.kodeJc.trim() !== '');

  // Peta nilai Ts bulanan per personil:
  // Ts = ((% Timesheet Tidak Overtime + % Timesheet Overtime) / 2) x 100%
  const personTsMonths = getPersonMonthlyTimesheet(name, timesheetAllData);
  const tsByMonth = new Map<string, { regAcc: number | null; otAcc: number | null; ts: number | null }>();
  personTsMonths.forEach(pm => {
    const regAcc = pm.regular ? pm.regular.accomplishment : null;
    const otAcc = pm.overtime ? pm.overtime.accomplishment : null;
    let ts: number | null = null;
    if (regAcc !== null && otAcc !== null) {
      ts = ((regAcc / 100 + otAcc / 100) / 2) * 100;
    } else if (regAcc !== null) {
      ts = regAcc;
    } else if (otAcc !== null) {
      ts = otAcc;
    }
    tsByMonth.set(pm.month, { regAcc, otAcc, ts });
  });

  const isDrawingType = (c: JobCardRow) =>
    (c.typeDrawing || 'Drawing').trim().toLowerCase() === 'drawing';

  const isNonDrawingReleased = (c: JobCardRow) =>
    Boolean((c.releaseFinish || '').trim() !== '' || (typeof c.score === 'number' && !isNaN(c.score)));

  // A = Efisiensi JO bulanan:
  // 1) Klasifikasi Plan Finish vs Release (untuk Drawing) / Release Finish (untuk Non Drawing) -> (130% / 100% / 80% / 69%) dirata-rata per bulan
  // 2) Ts bulanan = ((% Tidak Overtime + % Overtime) / 2) x 100%
  // 3) Hasil bulanan = Nilai Pertama% x Ts%
  const byMonth = new Map<string, number[]>();
  const byMonthDrawing = new Map<string, number[]>();
  const byMonthNonDrawing = new Map<string, number[]>();
  const byMonthCards = new Map<string, JobCardRow[]>();
  const rawCardDetails: {
    id: string;
    kodeJc: string;
    type: string;
    isDrawing: boolean;
    project: string;
    taskName: string;
    month: string;
    plannedJo: number;
    realJo: number;
    releaseDate: string;
    isHeld: boolean;
    baseScore: number | null;
  }[] = [];
  valid.forEach(c => {
    if ((c as any).noJobcardDesc) return;
    if (A_ONLY_REV0 && Number(c.rev) !== 0) return;
    const isDwg = isDrawingType(c);
    const effectiveReleaseDate = isDwg ? c.release : (c.releaseFinish || '');
    const mName = isoDateToMonthName(c.endDate) || isoDateToMonthName(effectiveReleaseDate) || isoDateToMonthName(c.startDate);
    if (mName) {
      if (!byMonthCards.has(mName)) byMonthCards.set(mName, []);
      byMonthCards.get(mName)!.push(c);
    }
    const score = calcEfisiensiJoScore(c.plannedJo, c.realJo, effectiveReleaseDate, c.isExcluded, c.holdScore);
    rawCardDetails.push({
      id: c.id,
      kodeJc: c.kodeJc,
      type: c.typeDrawing || 'Drawing',
      isDrawing: isDwg,
      project: c.project,
      taskName: c.taskName,
      month: mName || '-',
      plannedJo: c.plannedJo,
      realJo: c.realJo,
      releaseDate: effectiveReleaseDate,
      isHeld: !!c.isExcluded,
      baseScore: score,
    });
    if (score === null || !mName) return;
    if (!byMonth.has(mName)) byMonth.set(mName, []);
    byMonth.get(mName)!.push(score);
    if (isDwg) {
      if (!byMonthDrawing.has(mName)) byMonthDrawing.set(mName, []);
      byMonthDrawing.get(mName)!.push(score);
    } else {
      if (!byMonthNonDrawing.has(mName)) byMonthNonDrawing.set(mName, []);
      byMonthNonDrawing.get(mName)!.push(score);
    }
  });

  const monthlyEfisiensi: MonthlyEfisiensiDetail[] = [];
  const orderedMonths = Array.from(byMonth.keys()).sort((m1, m2) => {
    const i1 = MONTH_ORDER.indexOf(m1);
    const i2 = MONTH_ORDER.indexOf(m2);
    if (i1 !== -1 && i2 !== -1) return i1 - i2;
    return m1.localeCompare(m2);
  });

  orderedMonths.forEach(month => {
    const scores = byMonth.get(month) || [];
    if (scores.length === 0) return;
    const planReleaseScore = scores.reduce((s, v) => s + v, 0) / scores.length;
    const tsInfo = tsByMonth.get(month);
    const tsScore = tsInfo?.ts ?? null;
    const finalScore = tsScore !== null
      ? (planReleaseScore / 100) * (tsScore / 100) * 100
      : planReleaseScore;

    const dwgScores = byMonthDrawing.get(month) || [];
    const nonDwgScores = byMonthNonDrawing.get(month) || [];
    const dwgPlanScore = dwgScores.length > 0 ? dwgScores.reduce((s, v) => s + v, 0) / dwgScores.length : null;
    const nonDwgPlanScore = nonDwgScores.length > 0 ? nonDwgScores.reduce((s, v) => s + v, 0) / nonDwgScores.length : null;
    const drawingFinalScore = dwgPlanScore !== null
      ? (tsScore !== null ? (dwgPlanScore / 100) * (tsScore / 100) * 100 : dwgPlanScore)
      : null;
    const nonDrawingFinalScore = nonDwgPlanScore !== null
      ? (tsScore !== null ? (nonDwgPlanScore / 100) * (tsScore / 100) * 100 : nonDwgPlanScore)
      : null;

    const mCards = (byMonthCards.get(month) || []).filter(c => !c.isExcluded);
    const dwgCards = mCards.filter(isDrawingType);
    const nonDwgCards = mCards.filter(c => !isDrawingType(c));
    const dwgRel = dwgCards.filter(c => c.release !== '').length;
    const nonDwgRel = nonDwgCards.filter(isNonDrawingReleased).length;
    const nonDwgPct = nonDwgCards.length > 0 ? (nonDwgRel / nonDwgCards.length) * 100 : null;

    monthlyEfisiensi.push({
      month,
      planReleaseScore,
      regAcc: tsInfo?.regAcc ?? null,
      otAcc: tsInfo?.otAcc ?? null,
      tsScore,
      finalScore,
      drawingFinalScore,
      nonDrawingFinalScore,
      cardCount: scores.length,
      releaseDrawingPct: dwgCards.length > 0 ? (dwgRel / dwgCards.length) * 100 : null,
      releaseDrawingReleased: dwgRel,
      releaseDrawingTotal: dwgCards.length,
      nonReleaseDrawingPct: nonDwgPct,
      nonReleaseDrawingReleased: nonDwgRel,
      nonReleaseDrawingTotal: nonDwgCards.length,
    });
  });

  const a = monthlyEfisiensi.length
    ? Math.min(
        monthlyEfisiensi.reduce((s, d) => s + d.finalScore, 0) / monthlyEfisiensi.length,
        CAP_EFFICIENCY
      )
    : null;

  const efisiensiDrawingPct = avg(monthlyEfisiensi.map(d => d.drawingFinalScore));
  const efisiensiNonDrawingPct = avg(monthlyEfisiensi.map(d => d.nonDrawingFinalScore));
  const efisiensiCardDetails = rawCardDetails.map(d => {
    const tsInfo = d.month !== '-' ? tsByMonth.get(d.month) : undefined;
    const tsScore = tsInfo?.ts ?? null;
    const finalScore = d.baseScore !== null
      ? (tsScore !== null ? (d.baseScore / 100) * (tsScore / 100) * 100 : d.baseScore)
      : null;
    return { ...d, tsScore, finalScore };
  });
  const efisiensiDrawingCount = efisiensiCardDetails.filter(d => d.isDrawing).length;
  const efisiensiNonDrawingCount = efisiensiCardDetails.filter(d => !d.isDrawing).length;

  // B = Release Drawing = rata-rata dari Drawing dan Non Drawing (item Hold tidak ikut dihitung):
  // - Drawing       -> (jumlah Drawing sudah release / total Drawing) x 100%
  // - Non Drawing   -> (jumlah Non Drawing sudah release finish / total Non Drawing) x 100%
  const targets = valid.filter(c => !(c as any).noJobcardDesc && !c.isExcluded);
  const onTime = targets.filter(c => isDrawingType(c) ? c.release !== '' : isNonDrawingReleased(c));
  const drawingTargets = targets.filter(isDrawingType);
  const drawingReleased = drawingTargets.filter(c => c.release !== '').length;
  const nonDrawingTargets = targets.filter(c => !isDrawingType(c));
  const nonDrawingReleased = nonDrawingTargets.filter(isNonDrawingReleased).length;
  const releaseDrawingPct = drawingTargets.length ? (drawingReleased / drawingTargets.length) * 100 : null;
  const nonReleaseDrawingPct = nonDrawingTargets.length ? (nonDrawingReleased / nonDrawingTargets.length) * 100 : null;
  const b = avg([releaseDrawingPct, nonReleaseDrawingPct]);
  const releaseCardDetails = targets.map(c => {
    const isDwg = isDrawingType(c);
    const effectiveReleaseDate = isDwg ? c.release : (c.releaseFinish || '');
    const mName = isoDateToMonthName(c.endDate) || isoDateToMonthName(effectiveReleaseDate) || isoDateToMonthName(c.startDate);
    const isReleased = isDwg ? c.release !== '' : isNonDrawingReleased(c);
    return {
      id: c.id,
      kodeJc: c.kodeJc,
      type: c.typeDrawing || 'Drawing',
      isDrawing: isDwg,
      project: c.project,
      taskName: c.taskName,
      month: mName || '-',
      endDate: c.endDate || '',
      rev: c.rev || '',
      releaseDate: effectiveReleaseDate,
      score: typeof c.score === 'number' && !isNaN(c.score) ? c.score : null,
      isReleased,
    };
  });

  let kpi: number | null = null;
  if (a !== null && b !== null) kpi = WEIGHT_A * a + WEIGHT_B * b;
  else if (PARTIAL_KPI && a !== null) kpi = a;
  else if (PARTIAL_KPI && b !== null) kpi = b;

  return {
    name, biro, cards, a, b, kpi,
    targetRev0: targets.length,
    onTimeRev0: onTime.length,
    pendingCount: cards.length - valid.length,
    releaseDrawingPct,
    releaseDrawingReleased: drawingReleased,
    releaseDrawingTotal: drawingTargets.length,
    nonReleaseDrawingPct,
    nonReleaseDrawingReleased: nonDrawingReleased,
    nonReleaseDrawingTotal: nonDrawingTargets.length,
    monthlyEfisiensi,
    efisiensiDrawingPct,
    efisiensiDrawingCount,
    efisiensiNonDrawingPct,
    efisiensiNonDrawingCount,
    efisiensiCardDetails,
<<<<<<< HEAD
=======
    releaseCardDetails,
>>>>>>> main
  };
}

// memberNames = anggota biro dari master IM4 yang belum punya job card; tetap ditampilkan (skor "Belum Lengkap")
function buildBiroScore(
  id: string,
  name: string,
  cards: JobCardRow[],
  memberNames: string[] = [],
  timesheetAllData: Record<string, MonthTimesheetData> = {}
): BiroScore {
  const byPerson = new Map<string, JobCardRow[]>();
  cards.forEach(c => {
    const pk = cleanText(c.pic);
    if (!byPerson.has(pk)) byPerson.set(pk, []);
    byPerson.get(pk)!.push(c);
  });
  const persons: PersonScore[] = [];
  byPerson.forEach(list => persons.push(scorePerson(list[0].pic, name, list, timesheetAllData)));

  const seen = new Set(byPerson.keys());
  memberNames.forEach(n => {
    const k = cleanText(n);
    if (!seen.has(k)) { seen.add(k); persons.push(scorePerson(n, name, [], timesheetAllData)); }
  });

  persons.sort((x, y) => (y.kpi ?? -1) - (x.kpi ?? -1) || x.name.localeCompare(y.name));
  return {
    id, name, persons,
    kpi: avg(persons.map(p => p.kpi)),
    a: avg(persons.map(p => p.a)),
    b: avg(persons.map(p => p.b)),
    scored: persons.filter(p => p.kpi !== null).length,
  };
}

function buildDeptScore(id: string, name: string, biros: BiroScore[]): DeptScore {
  const allPersons = biros.flatMap(b => b.persons);
  return {
    id, name, biros,
    kpi: avg(allPersons.map(p => p.kpi)),
    a: avg(allPersons.map(p => p.a)),
    b: avg(allPersons.map(p => p.b)),
    personCount: allPersons.length,
    scored: allPersons.filter(p => p.kpi !== null).length,
  };
}

/* KPI per proyek untuk sekumpulan jobcard (biro / departemen / divisi).
   Tiap orang dihitung KPI-nya di proyek itu, lalu dirata-rata. */
function buildProjectScores(
  cards: JobCardRow[],
  timesheetAllData: Record<string, MonthTimesheetData> = {}
): ProjectScore[] {
  const byProj = new Map<string, Map<string, JobCardRow[]>>();
  cards.forEach(c => {
    const proj = c.project || '(tanpa proyek)';
    if (!byProj.has(proj)) byProj.set(proj, new Map());
    const pm = byProj.get(proj)!;
    const pk = cleanText(c.pic);
    if (!pm.has(pk)) pm.set(pk, []);
    pm.get(pk)!.push(c);
  });
  const out: ProjectScore[] = [];
  byProj.forEach((pm, project) => {
    const persons: PersonScore[] = [];
    pm.forEach(list => persons.push(scorePerson(list[0].pic, list[0].biro, list, timesheetAllData)));
    persons.sort((x, y) => (y.kpi ?? -1) - (x.kpi ?? -1) || x.name.localeCompare(y.name));
    let total = 0, released = 0;
    persons.forEach(pr => {
      const valid = pr.cards.filter(c => (!REQUIRE_JOBCARD_CODE || c.kodeJc.trim() !== '') && !(c as any).noJobcardDesc);
      total += valid.length;
      released += valid.filter(c => c.release !== '').length;
    });
    out.push({
      project, persons,
      kpi: avg(persons.map(x => x.kpi)),
      a: avg(persons.map(x => x.a)),
      b: avg(persons.map(x => x.b)),
      scored: persons.filter(x => x.kpi !== null).length,
      total, released,
    });
  });
  return out.sort((x, y) => x.project.localeCompare(y.project));
}

/* ========================= Komponen UI ========================= */
function Donut({ value, size = 120, color, text, stroke = 10 }: {
  value: number | null; size?: number; color: string; text?: string; stroke?: number;
}) {
  const r = 54;
  const c = 2 * Math.PI * r;
  const dash = value === null ? 0 : (Math.max(0, Math.min(100, value)) / 100) * c;
  const label = text ?? (value === null ? '—' : String(Math.round(value)));
  return (
    <svg width={size} height={size} viewBox="0 0 120 120" role="img" aria-label={label}>
      <circle cx="60" cy="60" r={r} fill="none" stroke="#e2e8f0" strokeWidth={stroke} />
      {dash > 0 && (
        <circle cx="60" cy="60" r={r} fill="none" stroke={color} strokeWidth={stroke} strokeLinecap="round"
          strokeDasharray={`${dash} ${c}`} transform="rotate(-90 60 60)" />
      )}
      <text x="60" y="60" textAnchor="middle" dominantBaseline="central" fontSize={size >= 150 ? 36 : size >= 100 ? 28 : 22}
        fontWeight={900} fill="#0f172a" className="kpi-donut-text">{label}</text>
    </svg>
  );
}

function Pill({ score }: { score: number | null }) {
  const cat = getCategory(score);
  return (
    <span className="inline-flex items-center justify-center text-[11px] font-semibold px-2.5 py-1 rounded-full text-white whitespace-nowrap shadow-xs" style={{ background: cat.color }}>
      {cat.label}
    </span>
  );
}

// Jumlah Plan JO dan Real JO dari sekumpulan jobcard (hanya yang sudah punya kode Jobcard bila aturannya demikian)
function sumJo(cards: JobCardRow[]) {
  const valid = cards.filter(c => !REQUIRE_JOBCARD_CODE || c.kodeJc.trim() !== '');
  return {
    plan: valid.reduce((s, c) => s + c.plannedJo, 0),
    real: valid.reduce((s, c) => s + c.realJo, 0),
  };
}

const round2 = (v: number) => Math.round(v * 100) / 100;

function ProjectBarChart({ rows, title, className = '' }: { rows: ProjectScore[]; title: string; className?: string }) {
  const H = 180;
  const [selected, setSelected] = useState<string | null>(null);

  const detail = useMemo(() => {
    const r = rows.find(x => x.project === selected);
    if (!r) return null;
    const total = sumJo(r.persons.flatMap(p => p.cards));
    const persons = r.persons
      .map(p => ({ name: p.name, biro: p.biro, ...sumJo(p.cards) }))
      .filter(p => p.plan > 0 || p.real > 0)
      .sort((x, y) => y.plan - x.plan);
    return { r, ...total, persons };
  }, [rows, selected]);

  const pctOf = (plan: number, real: number) => (plan > 0 ? (real / plan) * 100 : null);

  return (
    <div className={`bg-slate-900 border border-slate-800 rounded-2xl p-5 space-y-3 min-w-0 ${className}`}>
      <div className="flex items-center justify-between flex-wrap gap-2">
        <h2 className="text-sm font-bold text-white flex items-center gap-2">
          <Layers className="w-4 h-4 text-blue-400" /> {title} ({rows.length} proyek)
        </h2>
        <span className="text-[10px] text-slate-500">Rata-rata KPI individu per proyek · klik batang untuk detail Plan JO &amp; Real JO</span>
      </div>
      {rows.length === 0 ? (
        <div className="text-xs text-slate-500 italic py-10 text-center">Belum ada data proyek pada periode ini.</div>
      ) : (
        <div className="overflow-x-auto pb-1">
          <div className="flex gap-2" style={{ minWidth: rows.length * 64 + 36 }}>
            {/* Sumbu Y */}
            <div className="relative shrink-0 w-8" style={{ height: H }}>
              {[100, 75, 50, 25, 0].map(t => (
                <span key={t} className="absolute right-0 text-[11px] font-semibold text-slate-500 -translate-y-1/2" style={{ top: `${100 - t}%` }}>{t}</span>
              ))}
            </div>
            <div className="flex-1 min-w-0">
              {/* Area batang */}
              <div className="relative flex gap-3" style={{ height: H }}>
                {[0, 25, 50, 75, 100].map(t => (
                  <div key={t} className="absolute left-0 right-0 border-t border-slate-800 pointer-events-none" style={{ top: `${100 - t}%` }} />
                ))}
                {rows.map(r => {
                  const cat = getCategory(r.kpi);
                  const isSel = selected === r.project;
                  const dim = selected !== null && !isSel;
                  const tip = `${r.project}\nKPI ${fmt(r.kpi)} (${cat.label})\nA ${fmt(r.a)}${r.a !== null ? '%' : ''} · B ${fmt(r.b)}${r.b !== null ? '%' : ''}\n${r.released}/${r.total} drawing release\n${r.scored}/${r.persons.length} personel terhitung\n(klik untuk detail Plan JO & Real JO)`;
                  return (
                    <div key={r.project} title={tip}
                      onClick={() => setSelected(prev => (prev === r.project ? null : r.project))}
                      className="relative flex-1 min-w-[52px] h-full cursor-pointer transition-opacity"
                      style={{ opacity: dim ? 0.45 : 1 }}>
                      {r.kpi !== null ? (
                        <>
                          <div className={`absolute bottom-0 left-1/2 -translate-x-1/2 w-full max-w-[44px] rounded-t-md ${isSel ? 'ring-2 ring-blue-600' : ''}`}
                            style={{ height: `${Math.max(0, Math.min(100, r.kpi))}%`, background: cat.color }} />
                          <span className="absolute left-0 right-0 text-center text-xs font-extrabold text-slate-100"
                            style={{ bottom: `calc(${Math.max(0, Math.min(100, r.kpi))}% + 2px)` }}>{fmt(r.kpi, 0)}</span>
                        </>
                      ) : (
                        <span className="absolute left-0 right-0 bottom-1 text-center text-xs text-slate-500">—</span>
                      )}
                    </div>
                  );
                })}
              </div>
              {/* Label proyek */}
              <div className="flex gap-3 mt-1.5">
                {rows.map(r => (
                  <div key={r.project} title={r.project}
                    onClick={() => setSelected(prev => (prev === r.project ? null : r.project))}
                    className={`flex-1 min-w-[52px] text-center text-xs font-mono font-semibold truncate cursor-pointer ${selected === r.project ? 'text-white font-bold' : 'text-emerald-400'}`}>
                    {r.project}
                  </div>
                ))}
              </div>
            </div>
          </div>
        </div>
      )}

      {/* ===== Detail proyek yang diklik ===== */}
      {detail && (() => {
        const pct = pctOf(detail.plan, detail.real);
        const over = pct !== null && pct > 100;
        return (
          <div className="p-4 bg-slate-950 border border-slate-800 rounded-xl space-y-4">
            <div className="flex items-center justify-between gap-3">
              <div className="font-mono font-bold text-emerald-400 text-sm">{detail.r.project}</div>
              <button onClick={() => setSelected(null)}
                className="px-2.5 py-1 text-[11px] bg-slate-800 hover:bg-slate-700 text-slate-300 rounded border border-slate-700 cursor-pointer">Tutup</button>
            </div>

            <div className="grid grid-cols-3 gap-3 text-center">
              <div className="bg-slate-900 border border-slate-800 rounded-lg p-3">
                <div className="text-lg font-extrabold font-mono text-violet-300">{detail.plan ? round2(detail.plan) : '-'}</div>
                <div className="text-[10px] text-slate-400">Plan JO (jam)</div>
              </div>
              <div className="bg-slate-900 border border-slate-800 rounded-lg p-3">
                <div className="text-lg font-extrabold font-mono text-emerald-400">{detail.real ? round2(detail.real) : '-'}</div>
                <div className="text-[10px] text-slate-400">Real JO (jam)</div>
              </div>
              <div className="bg-slate-900 border border-slate-800 rounded-lg p-3">
                <div className={`text-lg font-extrabold font-mono ${over ? 'text-rose-300' : 'text-white'}`}>{pct === null ? '—' : `${Math.round(pct)}%`}</div>
                <div className="text-[10px] text-slate-400">Real JO ÷ Plan JO</div>
              </div>
            </div>

            {pct !== null && (
              <div className="space-y-1">
                <div className="h-2.5 bg-slate-800 rounded-full overflow-hidden">
                  <div className="h-2.5 rounded-full" style={{ width: `${Math.min(pct, 100)}%`, background: over ? '#fb7185' : '#34d399' }} />
                </div>
                <div className="text-[10px] text-slate-500">
                  {over ? 'Jam realisasi melebihi rencana (di atas 100%).' : 'Jam realisasi dibanding rencana.'}
                </div>
              </div>
            )}

            <div className="space-y-1.5">
              <div className="text-[11px] font-bold text-slate-300">Per personel ({detail.persons.length})</div>
              {detail.persons.length === 0 && (
                <div className="text-[11px] text-slate-500 italic">Belum ada Plan JO atau Real JO pada proyek ini.</div>
              )}
              {detail.persons.map(p => {
                const pp = pctOf(p.plan, p.real);
                return (
                  <div key={p.name} className="grid grid-cols-12 gap-2 items-center text-[11px] py-1 border-b border-slate-800/60 last:border-0">
                    <div className="col-span-5 text-slate-200 truncate" title={`${p.name} · ${p.biro}`}>{p.name}</div>
                    <div className="col-span-3 text-right font-mono text-violet-300">{p.plan ? round2(p.plan) : '-'}</div>
                    <div className="col-span-2 text-right font-mono text-emerald-400">{p.real ? round2(p.real) : '-'}</div>
                    <div className={`col-span-2 text-right font-mono font-bold ${pp !== null && pp > 100 ? 'text-rose-300' : 'text-slate-200'}`}>
                      {pp === null ? '—' : `${Math.round(pp)}%`}
                    </div>
                  </div>
                );
              })}
              <div className="grid grid-cols-12 gap-2 text-[10px] text-slate-500 pt-1">
                <div className="col-span-5" />
                <div className="col-span-3 text-right">Plan JO</div>
                <div className="col-span-2 text-right">Real JO</div>
                <div className="col-span-2 text-right">%</div>
              </div>
            </div>
          </div>
        );
      })()}
    </div>
  );
}

/* ============================= Halaman ============================= */
export default function KpiDashboardPage({ user, onLogout, onBack }: KpiDashboardPageProps) {
  const [cards, setCards] = useState<JobCardRow[]>([]);
  const [members, setMembers] = useState<MemberRow[]>([]);
  const [isLoading, setIsLoading] = useState(true);
  const [errorMsg, setErrorMsg] = useState('');
  const [period, setPeriod] = useState('all');
  const [selectedDept, setSelectedDept] = useState<string | null>(null);
  const [selectedBiro, setSelectedBiro] = useState<string | null>(null);
  const [selectedPerson, setSelectedPerson] = useState<string | null>(null);
  const [expandedProjects, setExpandedProjects] = useState<Record<string, boolean>>({});
  const [showAllPersonnel, setShowAllPersonnel] = useState(false);
  const [personnelSortOrder, setPersonnelSortOrder] = useState<'desc' | 'asc'>('desc');
  const [personnelSearch, setPersonnelSearch] = useState('');
  const [timesheetAllData, setTimesheetAllData] = useState(() => getAllTimesheetData());
  const [timesheetDetailModal, setTimesheetDetailModal] = useState<{
    month: string;
    personName: string;
    kind: 'overtime' | 'regular';
    accomplishment: number;
    otHours?: number;
    tsHours?: number;
    expectedTs?: number;
    totalTs?: number;
  } | null>(null);

  // State edit langsung di tabel Data pekerjaan (Type, Release Finish, Score, Hold)
  const [editingScoreId, setEditingScoreId] = useState<string | null>(null);
  const [editingScoreVal, setEditingScoreVal] = useState<string>('');
  const [editingReleaseFinishId, setEditingReleaseFinishId] = useState<string | null>(null);
  const [editingReleaseFinishVal, setEditingReleaseFinishVal] = useState<string>('');
  const [holdingCard, setHoldingCard] = useState<JobCardRow | null>(null);
  const [holdScoreInput, setHoldScoreInput] = useState<string>('');
  const [holdCommentInput, setHoldCommentInput] = useState<string>('');
  const [efisiensiDetailModal, setEfisiensiDetailModal] = useState<{
    kind: 'drawing' | 'non-drawing';
    personName: string;
    items: PersonScore['efisiensiCardDetails'];
  } | null>(null);
<<<<<<< HEAD
=======
  const [releaseDetailModal, setReleaseDetailModal] = useState<{
    kind: 'drawing' | 'non-drawing';
    personName: string;
    items: PersonScore['releaseCardDetails'];
  } | null>(null);
>>>>>>> main
  const [finalLock, setFinalLock] = useState<{ isFinal: boolean; lockedBy?: string; lockedAt?: string }>(() => {
    try {
      const saved = localStorage.getItem(FINAL_LOCK_STORAGE_KEY);
      return saved ? JSON.parse(saved) : { isFinal: false };
    } catch { return { isFinal: false }; }
  });
  const [kabiroLocks, setKabiroLocks] = useState<KabiroLocksMap>(() => {
    try {
      const saved = localStorage.getItem(KABIRO_LOCKS_STORAGE_KEY);
      const parsed = saved ? JSON.parse(saved) : {};
      return parsed && typeof parsed === 'object' ? parsed : {};
    } catch { return {}; }
  });
  const isFinalLocked = !!finalLock.isFinal;
  const isRendal = user.role === 'admin';
  const isKabiro = user.role === 'kabiro';

  const cleanUserNip = useMemo(
    () => String(user.nip || '').trim().replace(/\s+/g, '').replace(/\.0+$/, ''),
    [user.nip]
  );
  const cleanUserNama = useMemo(() => cleanText(user.nama || ''), [user.nama]);

  // Deteksi nama Biro milik Kabiro yang sedang login (dari master IM4)
  const myKabiroBiroName = useMemo(() => {
    if (!isKabiro) return '';
    const found = members.find(m => {
      const mNip = String(m.nip || '').trim().replace(/\s+/g, '').replace(/\.0+$/, '');
      const mNama = cleanText(m.nama || '');
      return (cleanUserNip && mNip && mNip === cleanUserNip) ||
        (mNama && cleanUserNama && (mNama === cleanUserNama || sameNameFuzzy(m.nama, user.nama)));
    });
    if (found && found.biro) {
      const deptMatch = (departmentsData || []).find(d =>
        isBiroMatch(d.name, found.dept || '') || d.biros.some(b => isBiroMatch(b.name, found.biro))
      );
      const biroMatch = deptMatch?.biros.find(b => isBiroMatch(b.name, found.biro));
      return biroMatch?.name || found.biro;
    }
    if (cleanUserNip === '105204676' || cleanUserNama.includes('diannuur')) {
      const deptMatch = (departmentsData || []).find(d => d.name.toLowerCase().includes('perencanaan'));
      const biroMatch = deptMatch?.biros.find(b => b.name.toLowerCase().includes('logistik'));
      return biroMatch?.name || 'Biro Dukungan Logistik Terpadu';
    }
    return '';
  }, [isKabiro, members, cleanUserNip, cleanUserNama, user.nama]);

  const getKabiroLockForBiro = useCallback((biroName?: string): KabiroLockEntry | null => {
    if (!biroName) return null;
    for (const entry of Object.values(kabiroLocks)) {
      if (!entry || !entry.isLocked) continue;
      if (entry.biroName && isBiroMatch(entry.biroName, biroName)) {
        return entry;
      }
    }
    return null;
  }, [kabiroLocks]);

  const myKabiroLockEntry = useMemo<KabiroLockEntry | null>(() => {
    if (!isKabiro) return null;
    for (const [k, entry] of Object.entries(kabiroLocks)) {
      if (!entry || !entry.isLocked) continue;
      const eNip = String(entry.lockedNip || '').trim().replace(/\s+/g, '').replace(/\.0+$/, '');
      const eNama = cleanText(entry.lockedBy || '');
      if (cleanUserNip && (eNip === cleanUserNip || k === `nip:${cleanUserNip}`)) return entry;
      if (cleanUserNama && (eNama === cleanUserNama || k === `nama:${cleanUserNama}`)) return entry;
      if (myKabiroBiroName && entry.biroName && isBiroMatch(entry.biroName, myKabiroBiroName)) return entry;
    }
    return null;
  }, [isKabiro, kabiroLocks, cleanUserNip, cleanUserNama, myKabiroBiroName]);

  const isMyKabiroLocked = !!myKabiroLockEntry;
<<<<<<< HEAD
  const lockedKabiroCount = useMemo(
    () => Object.values(kabiroLocks).filter(e => e && e.isLocked).length,
    [kabiroLocks]
  );

  // Aturan izin edit di halaman KPI Dashboard:
  // 1) Jika Rendal sudah klik Final -> Rendal maupun Kabiro TIDAK bisa edit apapun
  // 2) Jika Rendal belum klik Final:
  //    - Rendal TETAP bisa mengedit seluruh nilai walau Kabiro sudah mengunci
  //    - Kabiro yang sudah mengunci (atau Biro yang sudah dikunci Kabiro-nya) TIDAK bisa mengedit
=======

  const isMyKabiroBiro = useCallback((biroName?: string): boolean => {
    if (!isKabiro || !myKabiroBiroName || !biroName) return false;
    return isBiroMatch(myKabiroBiroName, biroName);
  }, [isKabiro, myKabiroBiroName]);

  // Aturan izin edit di halaman KPI Dashboard:
  // 1) Jika Rendal sudah klik Final -> Rendal maupun seluruh Kabiro TIDAK bisa edit apapun
  // 2) Jika Rendal belum klik Final:
  //    - Rendal TETAP bisa mengedit seluruh nilai walau Kabiro sudah klik Final di bironya
  //    - Kabiro HANYA bisa mengedit di bironya masing-masing, dan setelah Kabiro klik Final maka Kabiro tidak bisa edit lagi
>>>>>>> main
  const canEditBiro = useCallback((biroName?: string): boolean => {
    if (isFinalLocked) return false;
    if (isRendal) return true;
    if (isKabiro) {
<<<<<<< HEAD
      if (isMyKabiroLocked) return false;
      if (biroName && getKabiroLockForBiro(biroName)) return false;
      return true;
    }
    return false;
  }, [isFinalLocked, isRendal, isKabiro, isMyKabiroLocked, getKabiroLockForBiro]);
=======
      if (!biroName || !isMyKabiroBiro(biroName)) return false;
      if (isMyKabiroLocked) return false;
      if (getKabiroLockForBiro(biroName)) return false;
      return true;
    }
    return false;
  }, [isFinalLocked, isRendal, isKabiro, isMyKabiroBiro, isMyKabiroLocked, getKabiroLockForBiro]);
>>>>>>> main

  const refreshLockStatesFromStorage = useCallback(async () => {
    await Promise.all([
      supabase.storage.from(MASTER_BUCKET).download(FINAL_LOCK_FILE).then(async ({ data, error }) => {
        if (!error && data) {
          try {
            const parsed = JSON.parse(await data.text());
            if (parsed && typeof parsed.isFinal === 'boolean') {
              setFinalLock(parsed);
              localStorage.setItem(FINAL_LOCK_STORAGE_KEY, JSON.stringify(parsed));
            }
          } catch {}
        }
      }),
      supabase.storage.from(MASTER_BUCKET).download(KABIRO_LOCKS_FILE).then(async ({ data, error }) => {
        if (!error && data) {
          try {
            const parsed = JSON.parse(await data.text());
            if (parsed && typeof parsed === 'object') {
              setKabiroLocks(parsed);
              localStorage.setItem(KABIRO_LOCKS_STORAGE_KEY, JSON.stringify(parsed));
            }
          } catch {}
        }
      }),
    ]);
  }, []);

  useEffect(() => {
    void refreshLockStatesFromStorage();
    const handleStorage = (e: StorageEvent) => {
      if (e.key === TIMESHEET_STORAGE_KEY) {
        setTimesheetAllData(getAllTimesheetData());
      } else if (e.key === FINAL_LOCK_STORAGE_KEY && e.newValue) {
        try { setFinalLock(JSON.parse(e.newValue)); } catch {}
      } else if (e.key === KABIRO_LOCKS_STORAGE_KEY && e.newValue) {
        try { setKabiroLocks(JSON.parse(e.newValue)); } catch {}
      }
    };
    window.addEventListener('storage', handleStorage);
    return () => window.removeEventListener('storage', handleStorage);
  }, [refreshLockStatesFromStorage]);
  const toggleProject = (k: string) => setExpandedProjects(prev => ({ ...prev, [k]: !prev[k] }));

  const loadData = useCallback(async (forceArg?: boolean | React.MouseEvent) => {
    const forceRefresh = forceArg === true || (typeof forceArg === 'object' && forceArg !== null);
    setIsLoading(true);
    setErrorMsg('');
    void refreshLockStatesFromStorage();
    try {
      // Ambil seluruh baris job_cards: halaman pertama + count, lalu sisa halaman secara paralel
      const fetchAllJcRows = async () => {
        const first = await supabase.from('job_cards').select('*', { count: 'exact' }).range(0, 999);
        if (first.error) throw first.error;
        const all: any[] = [...(first.data || [])];
        const total = first.count ?? all.length;
        if (total > 1000 && all.length === 1000) {
          const ranges: [number, number][] = [];
          for (let from = 1000; from < total; from += 1000) {
            ranges.push([from, from + 999]);
          }
          const rest = await Promise.all(
            ranges.map(([s, e]) => supabase.from('job_cards').select('*').range(s, e))
          );
          for (const res of rest) {
            if (res.error) throw res.error;
            if (res.data) all.push(...res.data);
          }
        }
        return all;
      };

      const [jcAllData, tsRes, lineRes, realisasiParsed, im4Parsed, hourPlanner, dbTimesheet] = await Promise.all([
        fetchAllJcRows(),
        COUNT_DRAFT_TIMESHEET
          ? supabase.from('outsourcing_timesheets').select('id, status')
          : supabase.from('outsourcing_timesheets').select('id, status').neq('status', 'Draft'),
        supabase.from('outsourcing_timesheet_lines').select('timesheet_id, work_order_code, effective_hours, overtime_hours'),
        loadRealisasiCached(forceRefresh),
        loadIm4MembersCached(forceRefresh),
        loadHourPlannerCached(forceRefresh),
        loadTimesheetFromDatabase(),
      ]);
      if (dbTimesheet && Object.keys(dbTimesheet).length > 0) {
        setTimesheetAllData(dbTimesheet);
      }

      // Daftar pegawai organik (dan anggota per biro) dari master IM4
      const { organic, outsourcing, members: memberList } = im4Parsed;
      setMembers(memberList);
      if (organic.size === 0) {
        setCards([]);
        setErrorMsg('Master IM4 belum termuat, sehingga daftar pegawai organik tidak bisa ditentukan. Upload master IM4 terlebih dahulu.');
        return;
      }

      // Real JO dari Excel Realisasi JO (sudah ter-cache)
      const { excelMap, realRows } = realisasiParsed;

      // Cocokkan nama (job card / Realisasi) ke nama anggota organik IM4 (persis dulu, lalu longgar + memoize)
      const memberByKey = new Map<string, MemberRow>(memberList.map(m => [cleanText(m.nama), m] as [string, MemberRow]));
      const resolvedMemberCache = new Map<string, MemberRow | null>();
      const resolveMember = (name: string): MemberRow | null => {
        const k = cleanText(name);
        if (!k || outsourcing.has(k)) return null;
        if (resolvedMemberCache.has(k)) return resolvedMemberCache.get(k)!;
        const direct = memberByKey.get(k);
        if (direct) {
          resolvedMemberCache.set(k, direct);
          return direct;
        }
        const cands = memberList.filter(m => sameNameFuzzy(m.nama, name));
        const found = cands.length === 1 ? cands[0] : null;
        resolvedMemberCache.set(k, found);
        return found;
      };

      // Jam Realisasi per pegawai per Jobcard (kunci: nama IM4 | kode Jobcard)
      const personHours = new Map<string, number>();
      const jcWithNamedRows = new Set<string>();
      realRows.forEach(r => {
        const jcKey = cleanText(r.jobcard);
        jcWithNamedRows.add(jcKey);
        const m = resolveMember(r.nama);
        const who = cleanText(m ? m.nama : r.nama);
        const k = `${who}|${jcKey}`;
        personHours.set(k, (personHours.get(k) || 0) + r.hours);
      });
      const realHoursFor = (pic: string, jcKey: string): number => {
        if (!jcKey) return 0;
        if (!jcWithNamedRows.has(jcKey)) return excelMap.get(jcKey) || 0;   // file tanpa kolom nama
        return personHours.get(`${cleanText(pic)}|${jcKey}`) || 0;          // hanya jam milik orang ini
      };
      const planFromHourPlanner = (jcKey: string): number => {
        const hp = jcKey ? hourPlanner[jcKey] : undefined;
        return hp ? parseNumber(hp.hour) : 0;
      };

      // Real JO dari timesheet (kunci = kode Work Order = kode_jc)
      const statusById = new Map<string, string>();
      (tsRes.data || []).forEach((t: any) => statusById.set(t.id, t.status || 'Draft'));
      const tsMap = new Map<string, number>();
      (lineRes.data || []).forEach((l: any) => {
        const st = statusById.get(l.timesheet_id) || 'Draft';
        if (!COUNT_DRAFT_TIMESHEET && st === 'Draft') return;
        const key = cleanText(l.work_order_code || '');
        if (!key) return;
        tsMap.set(key, (tsMap.get(key) || 0) + parseNumber(l.effective_hours) + parseNumber(l.overtime_hours));
      });

      const revLocal = getLocalMap('task_rev_map');
      const releaseLocal = getLocalMap('task_release_map');
      const releaseFinishLocal = getLocalMap('task_release_finish_map');
      const typeLocal = getLocalMap('task_type_map');
      const excludeLocal = getLocalMap('task_excluded_map');

      const rows: JobCardRow[] = (jcAllData || []).map((row: any) => {
        const kodeJc = String(row.kode_jc || '').trim();
        const key = cleanText(kodeJc);
        const rawRev = row.rev !== undefined && row.rev !== null && String(row.rev).trim() !== ''
          ? String(row.rev) : String(revLocal[row.id] ?? '0');
        const rawReleaseStr = String(row.release ?? '').trim();
        const scoreMatch = rawReleaseStr.match(/^SCORE:\s*([\d.]+)$/i);
        const rawRelease = scoreMatch
          ? ''
          : (rawReleaseStr !== '' ? row.release : releaseLocal[row.id]);
        const rawReleaseFinish = (row.release_finish !== undefined && row.release_finish !== null && String(row.release_finish).trim() !== '')
          ? String(row.release_finish).trim()
          : (releaseFinishLocal[row.id] || '');
        const dbScore = row.score !== undefined && row.score !== null && String(row.score).trim() !== ''
          ? Number(row.score)
          : (scoreMatch ? Number(scoreMatch[1]) : null);
        const parsedScore = dbScore !== null && !isNaN(dbScore) ? dbScore : null;
        const localEx = excludeLocal[row.id];
        const isExcluded = row.is_excluded !== undefined && row.is_excluded !== null
          ? Boolean(row.is_excluded)
          : Boolean(localEx && typeof localEx === 'object' ? localEx.excluded : false);
        const excludeComment = (row.exclude_comment !== undefined && row.exclude_comment !== null && String(row.exclude_comment).trim() !== '')
          ? String(row.exclude_comment).trim()
          : String(localEx && typeof localEx === 'object' ? (localEx.comment || '') : '');
        const rawHoldScore = (row.hold_score !== undefined && row.hold_score !== null && String(row.hold_score).trim() !== '')
          ? Number(row.hold_score)
          : (localEx && typeof localEx === 'object' && localEx.holdScore !== undefined && localEx.holdScore !== null
              ? Number(localEx.holdScore)
              : null);
        const holdScore = rawHoldScore !== null && !isNaN(rawHoldScore) ? rawHoldScore : null;
        const rawPic = String(row.pic || row.personil_name || '').trim();
        const member = resolveMember(rawPic);
        const pic = member ? member.nama : rawPic;
        const plannedJo = parseNumber(row.jo) || planFromHourPlanner(key);
        const hp = key ? hourPlanner[key] : undefined;
        const normStart = normalizeDate(row.start_date || hp?.start);
        const normReleaseFinish = normalizeDate(rawReleaseFinish);
        const resolvedType = row.type || typeLocal[row.id] || 'Drawing';
        const isRowNonDrawing = String(resolvedType).trim().toLowerCase() !== 'drawing';
        const realJoFromFinish = isRowNonDrawing ? calculateRealJoFromReleaseFinish(normStart, normReleaseFinish) : null;
        const computedRealJo = realJoFromFinish !== null
          ? realJoFromFinish
          : (key ? realHoursFor(pic, key) + (tsMap.get(key) || 0) : 0);
        return {
          id: row.id,
          biro: row.biro_name || 'Tanpa Biro',
          pic,
          project: row.project || '',
          taskName: row.task_name || '',
          startDate: normStart,
          endDate: normalizeDate(row.end_date || hp?.end),
          plannedJo,
          kodeJc,
          rev: rawRev.trim() || '0',
          release: normalizeDate(rawRelease),
          releaseFinish: isRowNonDrawing ? normReleaseFinish : '',
          realJo: computedRealJo,
          typeDrawing: resolvedType,
          score: parsedScore,
          isExcluded,
          excludeComment,
          holdScore,
        };
      }).filter((r: JobCardRow) => {
        if (r.pic === '') return false;
        const k = cleanText(r.pic);
        return organic.has(k) && !outsourcing.has(k);   // hanya pegawai organik
      });

      // Jobcard yang ada di Realisasi JO tetapi belum diinput lewat Form -> tetap tampil sebagai penugasan
      // dan otomatis disinkronkan ke tabel job_cards Supabase agar juga muncul & bisa diedit di halaman tiap anggota
      const toSyncToDb: JobCardRow[] = [];
      if (INCLUDE_REALISASI_JOBCARDS && realRows.length > 0) {
        const existing = new Set(rows.filter(r => r.kodeJc).map(r => `${cleanText(r.pic)}|${cleanText(r.kodeJc)}`));
        const existingNoJcMap = new Map<string, JobCardRow>();
        rows.filter(r => !r.kodeJc).forEach(r => {
          const nk = `${cleanText(r.pic)}|${cleanText(r.project)}|${cleanText((r.taskName || '').slice(0, 60))}`;
          if (!existingNoJcMap.has(nk)) existingNoJcMap.set(nk, r);
        });
        const extra = new Map<string, JobCardRow>();

        // === Baris DENGAN jobcard: sudah ada kode Jobcard dari file yang diimpor ===
        realRows.filter(r => !r.noJobcard).forEach(r => {
          const m = resolveMember(r.nama);
          if (!m) return;   // bukan pegawai organik IM4
          const jcKey = cleanText(r.jobcard);
          const k = `${cleanText(m.nama)}|${jcKey}`;
          if (existing.has(k)) return;
          if (extra.has(k)) {
            // Jika baris sebelumnya di extra deskripsinya belum punya nomor gambar dan baris ini punya, perbarui deskripsinya
            const cur = extra.get(k)!;
            if (r.taskName && (!cur.taskName || (!extractDrawingNumber(cur.taskName) && extractDrawingNumber(r.taskName)))) {
              cur.taskName = r.taskName;
            }
            return;
          }
          const hp = hourPlanner[jcKey];
          const revMatch = (r.taskName || '').match(/(?:^|[\s_-])R(?:EV)?\.?\s*(\d{1,2})(?:$|[\s_-])/i);
          extra.set(k, {
            id: `realisasi-${k}`,
            biro: m.biro || 'Tanpa Biro',
            pic: m.nama,
            project: r.project,
            taskName: r.taskName,
            startDate: normalizeDate(hp?.start),
            endDate: normalizeDate(hp?.end),
            plannedJo: planFromHourPlanner(jcKey),
            kodeJc: r.jobcard,
            rev: revMatch ? String(parseInt(revMatch[1], 10)) : '0',
            release: '',
            realJo: realHoursFor(m.nama, jcKey) + (tsMap.get(jcKey) || 0),
            typeDrawing: 'Drawing',
            fromRealisasi: false,
          });
        });

        // === Baris TANPA jobcard: tampilkan sebagai penugasan dengan deskripsi ===
        // Khusus CORP2026: baca deskripsi, cari kode proyek dari Drawing Control Drive
        // Kelompokkan per (nama, project, woDesc) agar tidak duplikat per hari
        const noJcSeen = new Map<string, JobCardRow>();
        realRows.filter(r => r.noJobcard && r.woDesc).forEach(r => {
          const m = resolveMember(r.nama);
          if (!m) return;

          // Tentukan proyek: dari kolom Project atau ekstrak dari deskripsi
          let proj = r.project;
          const isCorp = proj.toUpperCase().startsWith('CORP');

          // Untuk CORP2026: coba ekstrak kode proyek dari deskripsi (misal "W000307 - INPUT PDM...")
          let derivedProjFromDesc = '';
          if (isCorp) {
            derivedProjFromDesc = extractProjectFromDesc(r.woDesc);
          }

          const effectiveProj = derivedProjFromDesc || proj;
          // Kunci unik: nama + project efektif + deskripsi (dedupe baris harian)
          const descKey = cleanText(r.woDesc.slice(0, 60));
          const nk = `${cleanText(m.nama)}|${cleanText(effectiveProj)}|${descKey}`;
          const existingDbNoJc = existingNoJcMap.get(nk);
          if (existingDbNoJc) {
            // Sudah tersimpan di database job_cards -> cukup lengkapi jam realisasi bila belum ada dari Release Finish
            if (!existingDbNoJc.releaseFinish) {
              existingDbNoJc.realJo = (existingDbNoJc.realJo || 0) + r.hours;
            }
            return;
          }
          const k = `nojc|${nk}`;
          if (noJcSeen.has(k)) {
            // Akumulasi jam
            const ex = noJcSeen.get(k)!;
            ex.realJo += r.hours;
            return;
          }
          noJcSeen.set(k, {
            id: `nojc-${k}`,
            biro: m.biro || 'Tanpa Biro',
            pic: m.nama,
            project: effectiveProj,
            taskName: r.woDesc,       // deskripsi sebagai nama task
            startDate: '',
            endDate: '',
            plannedJo: 0,
            kodeJc: '',               // tidak punya kode jobcard
            rev: '0',
            release: '',
            realJo: r.hours,
            typeDrawing: 'Drawing',
            fromRealisasi: true,
            noJobcardDesc: true,      // flag: ini baris tanpa jobcard dengan deskripsi
          } as any);
        });
        const newExtraList = [...extra.values(), ...noJcSeen.values()];
        rows.push(...newExtraList);
        toSyncToDb.push(...newExtraList);
      }

      setCards(rows);

      // Sinkronkan baris baru dari KPI (Realisasi JO) ke tabel job_cards Supabase
      // agar otomatis muncul & bisa diedit di halaman tiap anggota (Kabiro / Rendal)
      if (toSyncToDb.length > 0 && !isSyncingKpiCardsToDb) {
        isSyncingKpiCardsToDb = true;
        (async () => {
          try {
            const { data: biroList } = await supabase.from('biros').select('id, name');
            if (!biroList || biroList.length === 0) return;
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

            const idMap = new Map<string, string>();
            for (let i = 0; i < toSyncToDb.length; i += 40) {
              const batch = toSyncToDb.slice(i, i + 40);
              const payloads: any[] = batch.map(item => ({
                biro_id: resolveBiroId(item.biro),
                biro_name: item.biro || 'Tanpa Biro',
                personil_name: item.pic,
                pic: item.pic,
                project_code: item.project || '-',
                project: item.project || '-',
                task_name: item.taskName || '-',
                start_date: item.startDate || '',
                end_date: item.endDate || '',
                jo: item.plannedJo ? String(item.plannedJo) : '',
                kode_jc: item.kodeJc || '',
                status: 'approved',
                rev: item.rev || '0',
                release: item.release || '',
                type: item.typeDrawing || 'Drawing',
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
              if (inserted && inserted.length === batch.length) {
                batch.forEach((item, idx) => {
                  const newId = String((inserted as any)[idx].id);
                  idMap.set(item.id, newId);
                  item.id = newId;
                });
              }
            }
            if (idMap.size > 0) {
              setCards(prev => prev.map(c => idMap.has(c.id) ? { ...c, id: idMap.get(c.id)! } : c));
            }
          } catch (syncErr) {
            console.warn('Gagal menyinkronkan jobcard KPI ke database:', syncErr);
          } finally {
            isSyncingKpiCardsToDb = false;
          }
        })();
      }

      // Sinkronisasi otomatis tanggal Release dari Google Drive untuk kartu Drawing yang belum punya release
<<<<<<< HEAD
      // (Khusus proyek CORP2026: kolom Release dibiarkan kosong dan tidak disinkronkan dari Google Drive)
=======
      // (Proyek CORP2026 Type Drawing: dicari di spreadsheet proyek yang tertulis di deskripsi, atau seluruh spreadsheet;
      //  syaratnya NO DWG + DRAWING NAME harus sama)
>>>>>>> main
      const missingRelease = rows.filter(r =>
        (r.typeDrawing || 'Drawing').trim().toLowerCase() === 'drawing' &&
        !isCorpProject(r.project) &&
        (r.project || r.taskName) &&
        r.taskName &&
        !r.release
      );
      const lastSyncTs = Number(sessionStorage.getItem(DRIVE_SYNC_KEY) || '0');
      const shouldSyncDrive = forceRefresh || (Date.now() - lastSyncTs > DRIVE_SYNC_THROTTLE_MS);
      if (missingRelease.length > 0 && shouldSyncDrive) {
        sessionStorage.setItem(DRIVE_SYNC_KEY, String(Date.now()));
<<<<<<< HEAD
        const targetProjOf = (r: JobCardRow) => resolveDrawingProject(r.project, r.taskName);
        const baseProjs = missingRelease.map(targetProjOf).filter(p => p && !isCorpProject(p));
        const projects = Array.from(new Set(baseProjs)).sort((a, b) =>
          (isKnownDriveProject(b) ? 1 : 0) - (isKnownDriveProject(a) ? 1 : 0)
        );
=======
        const corpMissing = missingRelease.filter(r => isCorpProject(r.project) && !(r as any).noJobcardDesc);
        const normalMissing = missingRelease.filter(r => !isCorpProject(r.project));
        const targetProjOf = (r: JobCardRow) => resolveDrawingProject(r.project, r.taskName);
        const baseProjs = normalMissing.map(targetProjOf).filter(p => p && !isCorpProject(p));
        const projects = Array.from(new Set(baseProjs)).sort((a, b) =>
          (isKnownDriveProject(b) ? 1 : 0) - (isKnownDriveProject(a) ? 1 : 0)
        );
        const applyFound = async (found: Map<string, string>) => {
          if (found.size === 0) return;
          found.forEach((rel, id) => {
            const card = missingRelease.find(x => x.id === id);
            if (card) card.release = rel;
          });
          setCards(prev => prev.map(c => found.has(c.id) ? { ...c, release: found.get(c.id)! } : c));
          const ids = Array.from(found.keys());
          for (let j = 0; j < ids.length; j += 10) {
            await Promise.all(ids.slice(j, j + 10).map(async id => {
              const rel = found.get(id)!;
              saveLocalRelease(id, rel);
              if (!id.startsWith('realisasi-') && !id.startsWith('nojc-')) {
                try { await supabase.from('job_cards').update({ release: rel }).eq('id', id); } catch {}
              }
            }));
          }
        };
>>>>>>> main
        setTimeout(() => {
          (async () => {
            const rowsByProj = new Map<string, DrawingControlRow[]>();
            for (let i = 0; i < projects.length; i += 2) {
              const batchProjs = projects.slice(i, i + 2);
              await Promise.all(batchProjs.map(async p => {
                try { rowsByProj.set(p, await fetchDrawingRowsFor(p)); } catch { rowsByProj.set(p, []); }
              }));
              const batchFound = new Map<string, string>();
<<<<<<< HEAD
              missingRelease.forEach(r => {
=======
              normalMissing.forEach(r => {
>>>>>>> main
                if (r.release || batchFound.has(r.id)) return;
                const effProj = targetProjOf(r);
                if (!isCorpProject(effProj)) {
                  if (!batchProjs.includes(effProj)) return;
                  const rel = findReleaseInRows(rowsByProj.get(effProj) || [], r.taskName, r.rev || '0');
                  if (rel) batchFound.set(r.id, rel);
                }
              });
<<<<<<< HEAD
              if (batchFound.size > 0) {
                batchFound.forEach((rel, id) => {
                  const card = missingRelease.find(x => x.id === id);
                  if (card) card.release = rel;
                });
                setCards(prev => prev.map(c => batchFound.has(c.id) ? { ...c, release: batchFound.get(c.id)! } : c));
                const ids = Array.from(batchFound.keys());
                for (let j = 0; j < ids.length; j += 10) {
                  await Promise.all(ids.slice(j, j + 10).map(async id => {
                    const rel = batchFound.get(id)!;
                    saveLocalRelease(id, rel);
                    if (!id.startsWith('realisasi-') && !id.startsWith('nojc-')) {
                      try { await supabase.from('job_cards').update({ release: rel }).eq('id', id); } catch {}
                    }
                  }));
                }
              }
            }
=======
              await applyFound(batchFound);
            }
            const corpFound = new Map<string, string>();
            for (const r of corpMissing) {
              if (r.release) continue;
              try {
                const { release } = await findCorpDrawingRelease(r.taskName, r.rev || '0', fetchDrawingRowsFor);
                if (release) corpFound.set(r.id, release);
              } catch {}
            }
            await applyFound(corpFound);
>>>>>>> main
          })();
        }, 1200);
      }
    } catch (err: any) {
      console.error('Gagal memuat data KPI:', err);
      setErrorMsg(err?.message || 'Gagal memuat data KPI.');
    } finally {
      setIsLoading(false);
    }
  }, []);

  useEffect(() => { loadData(); }, [loadData]);

  const periodOptions = useMemo(() => {
    const set = new Set<string>();
    cards.forEach(c => {
      const refDate = c.endDate || c.startDate;
      if (refDate) set.add(refDate.slice(0, 7));
    });
    return Array.from(set).sort().reverse();
  }, [cards]);

  const periodLabel = (p: string) => {
    const [y, m] = p.split('-');
    const names = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];
    return `${names[Number(m) - 1]} ${y}`;
  };

  // Struktur: Departemen -> Biro -> Individu
  const deptScores = useMemo<DeptScore[]>(() => {
    const filtered = period === 'all' ? cards : cards.filter(c => (c.endDate || c.startDate).startsWith(period));
    const depts = departmentsData || [];

    // Setiap job card dipetakan ke SATU biro master (yang pertama cocok) agar tidak terhitung ganda
    const bucket = new Map<string, JobCardRow[]>();       // key: deptId|biroId
    const unmapped = new Map<string, JobCardRow[]>();     // key: nama biro mentah

    filtered.forEach(c => {
      let placed = false;
      for (const d of depts) {
        const b = d.biros.find(bb => isBiroMatch(c.biro, bb.name));
        if (b) {
          const k = `${d.id}|${b.id}`;
          if (!bucket.has(k)) bucket.set(k, []);
          bucket.get(k)!.push(c);
          placed = true;
          break;
        }
      }
      if (!placed) {
        if (!unmapped.has(c.biro)) unmapped.set(c.biro, []);
        unmapped.get(c.biro)!.push(c);
      }
    });

    // Anggota IM4 yang belum punya job card pada periode ini -> dipetakan ke biro master lewat biro di IM4
    const withCards = new Set(filtered.map(c => cleanText(c.pic)));
    const memberBucket = new Map<string, string[]>();     // key: deptId|biroId
    const memberUnmapped = new Map<string, string[]>();   // key: nama biro mentah dari IM4
    members.filter(m => !withCards.has(cleanText(m.nama))).forEach(m => {
      let placed = false;
      for (const d of depts) {
        const b = d.biros.find(bb => isBiroMatch(m.biro, bb.name));
        if (b) {
          const k = `${d.id}|${b.id}`;
          if (!memberBucket.has(k)) memberBucket.set(k, []);
          memberBucket.get(k)!.push(m.nama);
          placed = true;
          break;
        }
      }
      if (!placed) {
        const k = m.biro || 'Tanpa Biro';
        if (!memberUnmapped.has(k)) memberUnmapped.set(k, []);
        memberUnmapped.get(k)!.push(m.nama);
      }
    });

    const result: DeptScore[] = depts.map(d => {
      const biros = d.biros.map(b => {
        const k = `${d.id}|${b.id}`;
        return buildBiroScore(String(b.id), b.name, bucket.get(k) || [], memberBucket.get(k) || [], timesheetAllData);
      });
      return buildDeptScore(String(d.id), d.name, biros);
    });

    // "Lainnya" hanya muncul bila ada JOB CARD yang biro-nya tidak dikenali (peringatan).
    // Anggota IM4 tanpa job card yang biro-nya tidak cocok tidak lagi ditampung di sini.
    const otherNames = new Set<string>([...unmapped.keys()]);
    if (otherNames.size > 0) {
      const biros: BiroScore[] = [];
      otherNames.forEach(name =>
        biros.push(buildBiroScore(`other-${cleanText(name)}`, name, unmapped.get(name) || [], memberUnmapped.get(name) || [], timesheetAllData)));
      biros.sort((x, y) => x.name.localeCompare(y.name));
      result.push(buildDeptScore(OTHER_DEPT_ID, 'Lainnya (belum terpetakan)', biros));
    }
    return result;
  }, [cards, period, members, timesheetAllData]);

  const activeDept = deptScores.find(d => d.id === selectedDept) || null;
  const activeBiro = activeDept?.biros.find(b => b.id === selectedBiro) || null;
  const activePerson = activeBiro?.persons.find(p => p.name === selectedPerson) || null;

  const allPersonsWithMeta = useMemo(() => {
    return deptScores.flatMap(d =>
      d.biros.flatMap(b =>
        b.persons.map(p => ({ person: p, deptId: d.id, deptName: d.name, biroId: b.id, biroName: b.name }))
      )
    );
  }, [deptScores]);

  const sortedAllPersons = useMemo(() => {
    const q = personnelSearch.trim().toLowerCase();
    const filtered = q
      ? allPersonsWithMeta.filter(x =>
          x.person.name.toLowerCase().includes(q) ||
          x.biroName.toLowerCase().includes(q) ||
          x.deptName.toLowerCase().includes(q)
        )
      : [...allPersonsWithMeta];
    filtered.sort((x, y) => {
      const kx = x.person.kpi;
      const ky = y.person.kpi;
      // Personel yang belum punya nilai KPI (null) selalu ditaruh di bagian paling bawah
      if (kx === null && ky === null) return x.person.name.localeCompare(y.person.name);
      if (kx === null) return 1;
      if (ky === null) return -1;
      return personnelSortOrder === 'desc'
        ? (ky - kx) || x.person.name.localeCompare(y.person.name)
        : (kx - ky) || x.person.name.localeCompare(y.person.name);
    });
    return filtered;
  }, [allPersonsWithMeta, personnelSortOrder, personnelSearch]);
  const allPersons = useMemo(() => allPersonsWithMeta.map(x => x.person), [allPersonsWithMeta]);

  const buildPersonnelExportData = () => {
    const periodText = period === 'all' ? 'Semua Periode' : periodLabel(period);
    const orderText = personnelSortOrder === 'desc' ? 'Tertinggi ke Terendah' : 'Terendah ke Tertinggi';
    const head = [
      'No',
      'Nama Personel',
      'Biro',
      'Departemen',
      'A - Efisiensi JO (%)',
      'B - Release Drawing (%)',
      'Drawing Release',
      'Skor KPI',
      'Kategori',
      'Jumlah Tugas',
    ];
    const rows = sortedAllPersons.map((item, idx) => {
      const p = item.person;
      const cat = getCategory(p.kpi);
      const descOnlyCount = p.cards.filter(c => !!(c as any).noJobcardDesc).length;
      const realCardCount = p.cards.length - descOnlyCount;
      return [
        idx + 1,
        p.name,
        item.biroName,
        item.deptName,
        p.a !== null ? Number(p.a.toFixed(1)) : '-',
        p.b !== null ? Number(p.b.toFixed(1)) : '-',
        p.targetRev0 > 0 ? `${p.onTimeRev0}/${p.targetRev0}` : '-',
        p.kpi !== null ? Number(p.kpi.toFixed(1)) : '-',
        cat.label,
        realCardCount,
      ];
    });
    return { head, rows, periodText, orderText };
  };

  const exportPersonnelExcel = () => {
    const { head, rows, periodText, orderText } = buildPersonnelExportData();
    const ws = XLSX.utils.aoa_to_sheet([head, ...rows]);
    ws['!cols'] = [
      { wch: 6 },
      { wch: 32 },
      { wch: 36 },
      { wch: 40 },
      { wch: 20 },
      { wch: 22 },
      { wch: 16 },
      { wch: 12 },
      { wch: 16 },
      { wch: 14 },
    ];
    const wbOut = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wbOut, ws, 'Peringkat KPI');
    const safePeriod = periodText.replace(/\s+/g, '_');
    const safeOrder = personnelSortOrder === 'desc' ? 'Tertinggi_Terendah' : 'Terendah_Tertinggi';
    XLSX.writeFile(wbOut, `Peringkat_KPI_Personel_Divisi_Desain_${safeOrder}_${safePeriod}.xlsx`);
    void orderText;
  };

  const exportPersonnelPdf = () => {
    const { head, rows, periodText, orderText } = buildPersonnelExportData();
    const doc = new jsPDF({ orientation: 'landscape', unit: 'pt', format: 'a4' });

    doc.setFontSize(13);
    doc.text('PERINGKAT KPI SELURUH PERSONEL DIVISI DESAIN', 40, 34);
    doc.setFontSize(8.5);
    doc.text(
      `Urutan: ${orderText}  |  Periode: ${periodText}  |  Total Personel: ${rows.length} orang  |  Dicetak: ${new Date().toLocaleDateString('id-ID')}`,
      40,
      49
    );

    autoTable(doc, {
      head: [head],
      body: rows,
      startY: 58,
      theme: 'grid',
      styles: { fontSize: 7.5, cellPadding: 3.5, valign: 'middle' },
      headStyles: { fillColor: [30, 41, 59], textColor: 255, halign: 'center' },
      columnStyles: {
        0: { halign: 'center', cellWidth: 28 },
        4: { halign: 'right', cellWidth: 65 },
        5: { halign: 'right', cellWidth: 70 },
        6: { halign: 'center', cellWidth: 55 },
        7: { halign: 'right', cellWidth: 50, fontStyle: 'bold' },
        8: { halign: 'center', cellWidth: 65 },
        9: { halign: 'center', cellWidth: 48 },
      },
      didDrawPage: () => {
        const p = doc.getNumberOfPages();
        doc.setFontSize(8);
        doc.text(`Hal. ${p}`, doc.internal.pageSize.getWidth() - 60, doc.internal.pageSize.getHeight() - 18);
      },
    });

    const safePeriod = periodText.replace(/\s+/g, '_');
    const safeOrder = personnelSortOrder === 'desc' ? 'Tertinggi_Terendah' : 'Terendah_Tertinggi';
    doc.save(`Peringkat_KPI_Personel_Divisi_Desain_${safeOrder}_${safePeriod}.pdf`);
  };

  const divisionProjects = useMemo(
    () => buildProjectScores(deptScores.flatMap(d => d.biros.flatMap(b => b.persons.flatMap(p => p.cards))), timesheetAllData),
    [deptScores, timesheetAllData]
  );
  const deptProjects = useMemo(
    () => activeDept ? buildProjectScores(activeDept.biros.flatMap(b => b.persons.flatMap(p => p.cards)), timesheetAllData) : [],
    [activeDept, timesheetAllData]
  );
  const biroProjects = useMemo(
    () => activeBiro ? buildProjectScores(activeBiro.persons.flatMap(p => p.cards), timesheetAllData) : [],
    [activeBiro, timesheetAllData]
  );
  const divisionKpi = avg(allPersons.map(p => p.kpi));

  const goBack = () => {
    if (selectedPerson) setSelectedPerson(null);
    else if (selectedBiro) setSelectedBiro(null);
    else if (selectedDept) setSelectedDept(null);
  };

  const legend = [
    { label: 'Excellent', range: '≥ 90', color: '#34d399' },
    { label: 'Good', range: '80–89', color: '#4cc2ff' },
    { label: 'Fair', range: '70–79', color: '#fbbf24' },
    { label: 'Poor', range: '< 70', color: '#fb7185' },
  ];

  const cardStatus = (c: JobCardRow): { text: string; cls: string } => {
    if (c.isExcluded) {
      return { text: 'HOLD', cls: 'text-rose-400' };
    }
    if ((c as any).noJobcardDesc) return { text: 'Deskripsi kegiatan (tanpa Jobcard)', cls: 'text-slate-400' };
    if (REQUIRE_JOBCARD_CODE && !c.kodeJc) return { text: 'Menunggu Planner', cls: 'text-rose-300' };
    const isNonDwg = (c.typeDrawing || 'Drawing').trim().toLowerCase() !== 'drawing';
    if (isNonDwg) {
      if (!c.releaseFinish) return { text: 'Error (Belum Release)', cls: 'text-rose-400' };
      return { text: `Sudah release (Rev ${c.rev})`, cls: 'text-emerald-300' };
    }
    if (!c.release) return { text: 'Error (Belum Release)', cls: 'text-rose-400' };
    return { text: `Sudah release (Rev ${c.rev})`, cls: 'text-emerald-300' };
  };

  const handleToggleFinalLock = async () => {
    if (!isRendal || isFinalLocked) return;
    if (!window.confirm('Tandai KPI Dashboard sebagai FINAL? Setelah Final, Rendal dan Kabiro tidak dapat mengedit data apapun di halaman KPI Dashboard.')) {
      return;
    }
    setEditingScoreId(null);
    setEditingScoreVal('');
    setEditingReleaseFinishId(null);
    setEditingReleaseFinishVal('');
    setHoldingCard(null);
    const nextLock = {
      isFinal: true,
      lockedBy: user.nama,
      lockedAt: new Date().toISOString(),
    };
    setFinalLock(nextLock);
    try { localStorage.setItem(FINAL_LOCK_STORAGE_KEY, JSON.stringify(nextLock)); } catch {}
    try {
      const blob = new Blob([JSON.stringify(nextLock)], { type: 'application/json' });
      await supabase.storage.from(MASTER_BUCKET).upload(FINAL_LOCK_FILE, blob, {
        upsert: true,
        contentType: 'application/json',
      });
    } catch {}
  };

<<<<<<< HEAD
  const handleUnlockFinalLock = async () => {
    if (!isRendal || !isFinalLocked) return;
    if (!window.confirm('Buka kunci FINAL KPI Dashboard (Unlock)?')) {
      return;
    }
    const nextLock = {
      isFinal: false,
      lockedBy: '',
      lockedAt: '',
    };
    setFinalLock(nextLock);
    try { localStorage.setItem(FINAL_LOCK_STORAGE_KEY, JSON.stringify(nextLock)); } catch {}
    try {
      const blob = new Blob([JSON.stringify(nextLock)], { type: 'application/json' });
      await supabase.storage.from(MASTER_BUCKET).upload(FINAL_LOCK_FILE, blob, {
        upsert: true,
        contentType: 'application/json',
      });
    } catch {}
  };

  const handleUnlockKabiroBiro = async (biroName?: string, e?: React.MouseEvent) => {
    if (e) e.stopPropagation();
    if (!isRendal) return;
    const targetMsg = biroName
      ? `Buka kunci Kabiro untuk "${biroName}" agar Kabiro dapat mengedit kembali?`
      : 'Buka seluruh kunci Kabiro agar semua Kabiro dapat mengedit kembali?';
    if (!window.confirm(targetMsg)) return;

    let latestMap: KabiroLocksMap = { ...kabiroLocks };
    try {
      const { data, error } = await supabase.storage.from(MASTER_BUCKET).download(KABIRO_LOCKS_FILE);
      if (!error && data) {
        const remote = JSON.parse(await data.text());
        if (remote && typeof remote === 'object') {
          latestMap = { ...remote, ...latestMap };
        }
      }
    } catch {}

    const nextMap: KabiroLocksMap = {};
    if (biroName) {
      for (const [k, entry] of Object.entries(latestMap)) {
        if (!entry || !entry.isLocked) continue;
        if (entry.biroName && isBiroMatch(entry.biroName, biroName)) continue;
        nextMap[k] = entry;
      }
    }
    setKabiroLocks(nextMap);
    try { localStorage.setItem(KABIRO_LOCKS_STORAGE_KEY, JSON.stringify(nextMap)); } catch {}
    try {
      const blob = new Blob([JSON.stringify(nextMap)], { type: 'application/json' });
      await supabase.storage.from(MASTER_BUCKET).upload(KABIRO_LOCKS_FILE, blob, {
        upsert: true,
        contentType: 'application/json',
      });
    } catch {}
  };

  const handleLockKabiro = async () => {
    if (!isKabiro || isFinalLocked || isMyKabiroLocked) return;
    const labelBiro = myKabiroBiroName ? ` (${myKabiroBiroName})` : '';
    if (!window.confirm(`Kunci penilaian KPI untuk Kabiro ${user.nama}${labelBiro}?\n\nSetelah dikunci, Anda tidak dapat lagi mengedit nilai di halaman KPI Dashboard (Rendal masih dapat mengedit sebelum ditandai Final).`)) {
=======
  const handleLockKabiro = async () => {
    if (!isKabiro || isFinalLocked || isMyKabiroLocked) return;
    if (!myKabiroBiroName) {
      alert('Biro Anda belum terdeteksi dari data master IM4. Muat ulang data terlebih dahulu.');
      return;
    }
    if (!window.confirm(`Tandai KPI untuk "${myKabiroBiroName}" sebagai FINAL oleh Kabiro (${user.nama})?\n\nSetelah di-Final, Anda tidak dapat lagi mengedit nilai di biro ini (Rendal masih dapat mengedit sebelum Final Rendal).`)) {
>>>>>>> main
      return;
    }
    setEditingScoreId(null);
    setEditingScoreVal('');
    setEditingReleaseFinishId(null);
    setEditingReleaseFinishVal('');
    setHoldingCard(null);

    let latestMap: KabiroLocksMap = { ...kabiroLocks };
    try {
      const { data, error } = await supabase.storage.from(MASTER_BUCKET).download(KABIRO_LOCKS_FILE);
      if (!error && data) {
        const remote = JSON.parse(await data.text());
        if (remote && typeof remote === 'object') {
          latestMap = { ...remote, ...latestMap };
        }
      }
    } catch {}

    const lockKey = cleanUserNip ? `nip:${cleanUserNip}` : `nama:${cleanUserNama || cleanText(user.nama)}`;
    const entry: KabiroLockEntry = {
      isLocked: true,
      biroName: myKabiroBiroName || '',
      lockedBy: user.nama,
      lockedNip: cleanUserNip,
      lockedAt: new Date().toISOString(),
    };
    const nextMap: KabiroLocksMap = {
      ...latestMap,
      [lockKey]: entry,
    };
    setKabiroLocks(nextMap);
    try { localStorage.setItem(KABIRO_LOCKS_STORAGE_KEY, JSON.stringify(nextMap)); } catch {}
    try {
      const blob = new Blob([JSON.stringify(nextMap)], { type: 'application/json' });
      await supabase.storage.from(MASTER_BUCKET).upload(KABIRO_LOCKS_FILE, blob, {
        upsert: true,
        contentType: 'application/json',
      });
    } catch {}
  };

  const handleChangeCardType = async (card: JobCardRow, newType: string) => {
    if (!canEditBiro(card.biro)) return;
    const cleanT = newType || 'Drawing';
    try {
      const map = JSON.parse(localStorage.getItem('task_type_map') || '{}');
      map[card.id] = cleanT;
      localStorage.setItem('task_type_map', JSON.stringify(map));
    } catch {}
    if (!card.id.startsWith('realisasi-') && !card.id.startsWith('nojc-')) {
      const { error } = await supabase.from('job_cards').update({ type: cleanT }).eq('id', card.id);
      if (error) {
        const msg = `${error.message || ''} ${(error as any).details || ''}`.toLowerCase();
        if (!msg.includes('type')) {
          alert('Gagal menyimpan Type ke database: ' + error.message);
          return;
        }
      }
    }
    const isNonDwg = cleanT.trim().toLowerCase() !== 'drawing';
    let savedRf = card.releaseFinish || '';
    if (isNonDwg && !savedRf) {
      const rfMap = getLocalMap('task_release_finish_map');
      if (rfMap[card.id]) savedRf = normalizeDate(rfMap[card.id]);
    }
    setCards(prev => prev.map(c => {
      if (c.id !== card.id) return c;
      const rf = isNonDwg ? savedRf : '';
      const realFromRf = isNonDwg ? calculateRealJoFromReleaseFinish(c.startDate, rf) : null;
      return {
        ...c,
        typeDrawing: cleanT,
        releaseFinish: rf,
        realJo: realFromRf !== null ? realFromRf : c.realJo,
      };
    }));
  };

  const handleQuickSaveReleaseFinish = async (card: JobCardRow, newVal: string) => {
    if (!canEditBiro(card.biro)) return;
    const trimmed = newVal.trim();
    if (!card.id.startsWith('realisasi-') && !card.id.startsWith('nojc-')) {
      const { error } = await supabase.from('job_cards').update({ release_finish: trimmed }).eq('id', card.id);
      if (error) {
        const msg = `${error.message || ''} ${(error as any).details || ''}`.toLowerCase();
        if (!msg.includes('release_finish')) {
          alert('Gagal menyimpan Release Finish: ' + error.message);
          return;
        }
      }
    }
    try {
      const map = JSON.parse(localStorage.getItem('task_release_finish_map') || '{}');
      map[card.id] = trimmed;
      localStorage.setItem('task_release_finish_map', JSON.stringify(map));
    } catch {}
    setCards(prev => prev.map(c => {
      if (c.id !== card.id) return c;
      const normRf = normalizeDate(trimmed);
      const realFromRf = calculateRealJoFromReleaseFinish(c.startDate, normRf);
      return {
        ...c,
        releaseFinish: normRf,
        realJo: realFromRf !== null ? realFromRf : c.realJo,
      };
    }));
    setEditingReleaseFinishId(null);
    setEditingReleaseFinishVal('');
  };

  const handleQuickSaveScore = async (card: JobCardRow, rawVal: string) => {
    if (!canEditBiro(card.biro)) return;
    const trimmed = rawVal.trim();
    const numVal = trimmed === '' ? null : Number(trimmed.replace(',', '.'));
    if (numVal !== null && (isNaN(numVal) || numVal < 1 || numVal > 100)) {
      alert('Masukkan nilai Score antara 1 sampai 100.');
      return;
    }
    const now = new Date();
    const todayIso = `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}-${String(now.getDate()).padStart(2, '0')}`;
    const autoReleaseFinish = numVal === 100
      ? (String(card.releaseFinish || '').trim() || todayIso)
      : card.releaseFinish;

    if (!card.id.startsWith('realisasi-') && !card.id.startsWith('nojc-')) {
      const updateObj: any = { score: numVal };
      if (numVal === 100 && autoReleaseFinish) {
        updateObj.release_finish = autoReleaseFinish;
      }
      const { error } = await supabase.from('job_cards').update(updateObj).eq('id', card.id);
      if (error) {
        const msg = `${error.message || ''} ${(error as any).details || ''}`.toLowerCase();
        if (msg.includes('release_finish')) {
          delete updateObj.release_finish;
          const retry = await supabase.from('job_cards').update(updateObj).eq('id', card.id);
          if (retry.error) {
            const { error: fallbackErr } = await supabase
              .from('job_cards')
              .update({ release: numVal !== null ? `SCORE:${numVal}` : '' })
              .eq('id', card.id);
            if (fallbackErr) {
              alert('Gagal menyimpan Score ke database: ' + fallbackErr.message);
              return;
            }
          }
        } else {
          const { error: fallbackErr } = await supabase
            .from('job_cards')
            .update({ release: numVal !== null ? `SCORE:${numVal}` : '' })
            .eq('id', card.id);
          if (fallbackErr) {
            alert('Gagal menyimpan Score ke database: ' + fallbackErr.message);
            return;
          }
        }
      }
    }
    if (numVal === 100 && autoReleaseFinish) {
      try {
        const map = JSON.parse(localStorage.getItem('task_release_finish_map') || '{}');
        map[card.id] = autoReleaseFinish;
        localStorage.setItem('task_release_finish_map', JSON.stringify(map));
      } catch {}
    }
    setCards(prev => prev.map(c => {
      if (c.id !== card.id) return c;
      const nextRf = numVal === 100 && autoReleaseFinish ? autoReleaseFinish : c.releaseFinish;
      const realFromRf = numVal === 100 && nextRf ? calculateRealJoFromReleaseFinish(c.startDate, nextRf) : null;
      return {
        ...c,
        score: numVal,
        releaseFinish: nextRf,
        realJo: realFromRf !== null ? realFromRf : c.realJo,
      };
    }));
    setEditingScoreId(null);
    setEditingScoreVal('');
  };

  const applyHoldStatus = async (card: JobCardRow, excluded: boolean, comment: string, holdScore: number | null) => {
    const cleanComment = excluded ? comment.trim() : '';
    const cleanHoldScore = excluded ? holdScore : null;
    if (!card.id.startsWith('realisasi-') && !card.id.startsWith('nojc-')) {
      const payload: any = { is_excluded: excluded, exclude_comment: cleanComment, hold_score: cleanHoldScore };
      let { error } = await supabase.from('job_cards').update(payload).eq('id', card.id);
      if (error) {
        const msg = `${error.message || ''} ${(error as any).details || ''}`.toLowerCase();
        if (msg.includes('hold_score')) {
          delete payload.hold_score;
          const retry = await supabase.from('job_cards').update(payload).eq('id', card.id);
          error = retry.error;
        }
        const msg2 = error ? `${error.message || ''} ${(error as any).details || ''}`.toLowerCase() : '';
        if (error && !msg2.includes('is_excluded') && !msg2.includes('exclude_comment') && !msg2.includes('hold_score')) {
          alert('Gagal menyimpan status Hold: ' + error.message);
          return false;
        }
      }
    }
    try {
      const map = JSON.parse(localStorage.getItem('task_excluded_map') || '{}');
      if (excluded) map[card.id] = { excluded: true, comment: cleanComment, holdScore: cleanHoldScore };
      else delete map[card.id];
      localStorage.setItem('task_excluded_map', JSON.stringify(map));
    } catch {}
    setCards(prev => prev.map(c => c.id === card.id ? { ...c, isExcluded: excluded, excludeComment: cleanComment, holdScore: cleanHoldScore } : c));
    return true;
  };

  const handleToggleHoldClick = async (card: JobCardRow) => {
    if (!canEditBiro(card.biro)) return;
    if (card.isExcluded) {
      await applyHoldStatus(card, false, '', null);
    } else {
      setHoldingCard(card);
      setHoldScoreInput(typeof card.holdScore === 'number' && !isNaN(card.holdScore) ? String(card.holdScore) : '');
      setHoldCommentInput(card.excludeComment || '');
    }
  };

  const handleConfirmHold = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!holdingCard || !canEditBiro(holdingCard.biro)) return;
    const numScore = Number(holdScoreInput.trim().replace(',', '.'));
    if (holdScoreInput.trim() === '' || isNaN(numScore) || numScore < 1 || numScore > 99) {
      alert('Masukkan nilai Score / Progress antara 1 sampai 99.');
      return;
    }
    const ok = await applyHoldStatus(holdingCard, true, holdCommentInput, numScore);
    if (ok) {
      setHoldingCard(null);
      setHoldScoreInput('');
      setHoldCommentInput('');
    }
  };

  const pageTitle = activePerson ? activePerson.name
    : activeBiro ? activeBiro.name
    : activeDept ? activeDept.name
    : 'KPI Individual — Per Departemen';

  return (
    <div className="bg-slate-950 text-slate-100 min-h-screen font-sans">
      <header className="sticky top-0 z-30 bg-[#0b111e]/95 backdrop-blur border-b border-slate-800">
        <div className="max-w-6xl mx-auto px-4 h-16 flex items-center justify-between gap-3">
          <div className="flex items-center gap-2.5">
            <div className="p-1.5 bg-blue-600/15 border border-blue-500/30 rounded-md text-blue-400"><Building2 className="w-4 h-4" /></div>
            <span className="font-bold text-sm text-white tracking-tight">DIVISI DESAIN</span>
            <span className="text-slate-700">|</span>
            <span className="text-xs font-medium text-slate-300">Dashboard KPI Individual</span>
          </div>
          <div className="flex items-center gap-2">
            <span className="text-xs text-slate-400 hidden sm:inline mr-1">{user.nama}</span>
            {onBack && (
              <button onClick={onBack}
                className="kpi-portal-button px-3 py-1.5 text-xs bg-slate-800 hover:bg-slate-700 text-slate-200 rounded-md border border-slate-700 cursor-pointer transition flex items-center gap-1">
                <ArrowLeft className="w-3.5 h-3.5" /> Ke Portal
              </button>
            )}
            {isRendal && (
<<<<<<< HEAD
              <>
                <button
                  onClick={handleToggleFinalLock}
                  disabled={isFinalLocked}
                  title={
                    isFinalLocked
                      ? `KPI sudah Final${finalLock.lockedBy ? ` oleh ${finalLock.lockedBy}` : ''} — Rendal & Kabiro tidak bisa mengedit`
                      : 'Tandai KPI sebagai Final (kunci edit untuk Rendal & seluruh Kabiro)'
                  }
                  className={`px-3 py-1.5 text-xs font-bold rounded-md border flex items-center gap-1.5 transition ${
                    isFinalLocked
                      ? 'bg-rose-500/15 text-rose-300 border-rose-500/40 cursor-not-allowed'
                      : 'bg-amber-600 hover:bg-amber-500 text-white border-amber-500 cursor-pointer shadow'
                  }`}
                >
                  <Lock className="w-3.5 h-3.5" />
                  <span>{isFinalLocked ? 'FINAL (Terkunci)' : 'Final'}</span>
                </button>
                {isFinalLocked && (
                  <button
                    onClick={handleUnlockFinalLock}
                    title="Buka kembali kunci FINAL (Unlock untuk testing / revisi)"
                    className="px-3 py-1.5 text-xs font-bold rounded-md border flex items-center gap-1.5 transition bg-sky-600 hover:bg-sky-500 text-white border-sky-500 cursor-pointer shadow"
                  >
                    <Unlock className="w-3.5 h-3.5" />
                    <span>Unlock</span>
                  </button>
                )}
                {!isFinalLocked && lockedKabiroCount > 0 && (
                  <button
                    onClick={() => handleUnlockKabiroBiro()}
                    title="Buka seluruh kunci Kabiro (untuk testing)"
                    className="px-2.5 py-1.5 text-xs font-semibold rounded-md border flex items-center gap-1.5 transition bg-slate-800 hover:bg-slate-700 text-amber-300 border-amber-500/40 cursor-pointer"
                  >
                    <Unlock className="w-3.5 h-3.5" />
                    <span>Unlock Kabiro ({lockedKabiroCount})</span>
                  </button>
                )}
              </>
            )}
            {isKabiro && (
              <button
                onClick={handleLockKabiro}
                disabled={isFinalLocked || isMyKabiroLocked}
                title={
                  isFinalLocked
                    ? `KPI sudah Final${finalLock.lockedBy ? ` oleh ${finalLock.lockedBy}` : ''} — Rendal & Kabiro tidak bisa mengedit`
                    : isMyKabiroLocked
                      ? `Sudah dikunci oleh ${myKabiroLockEntry?.lockedBy || user.nama} — Kabiro tidak bisa mengedit (Rendal masih dapat mengedit sebelum Final)`
                      : `Kunci penilaian KPI Kabiro${myKabiroBiroName ? ` (${myKabiroBiroName})` : ''}`
=======
              <button
                onClick={handleToggleFinalLock}
                disabled={isFinalLocked}
                title={
                  isFinalLocked
                    ? `KPI sudah Final${finalLock.lockedBy ? ` oleh ${finalLock.lockedBy}` : ''} — Rendal & Kabiro tidak bisa mengedit`
                    : 'Tandai KPI sebagai Final (kunci edit untuk Rendal & seluruh Kabiro)'
                }
                className={`px-3 py-1.5 text-xs font-bold rounded-md border flex items-center gap-1.5 transition ${
                  isFinalLocked
                    ? 'bg-rose-500/15 text-rose-300 border-rose-500/40 cursor-not-allowed'
                    : 'bg-amber-600 hover:bg-amber-500 text-white border-amber-500 cursor-pointer shadow'
                }`}
              >
                <Lock className="w-3.5 h-3.5" />
                <span>{isFinalLocked ? 'FINAL (Terkunci)' : 'Final'}</span>
              </button>
            )}
            {isKabiro && (!activeBiro || isMyKabiroBiro(activeBiro.name)) && (
              <button
                onClick={handleLockKabiro}
                disabled={isFinalLocked || isMyKabiroLocked || !myKabiroBiroName}
                title={
                  isFinalLocked
                    ? `KPI sudah di-Final oleh Rendal${finalLock.lockedBy ? ` (${finalLock.lockedBy})` : ''} — Rendal & Kabiro tidak bisa mengedit`
                    : isMyKabiroLocked
                      ? `Biro ${myKabiroBiroName || 'Anda'} sudah di-Final oleh ${myKabiroLockEntry?.lockedBy || user.nama} — Kabiro tidak bisa mengedit (Rendal masih dapat mengedit sebelum Final Rendal)`
                      : `Final penilaian KPI khusus ${myKabiroBiroName || 'Biro Anda'}`
>>>>>>> main
                }
                className={`px-3 py-1.5 text-xs font-bold rounded-md border flex items-center gap-1.5 transition ${
                  isFinalLocked
                    ? 'bg-rose-500/15 text-rose-300 border-rose-500/40 cursor-not-allowed'
                    : isMyKabiroLocked
                      ? 'bg-amber-500/15 text-amber-300 border-amber-500/40 cursor-not-allowed'
                      : 'bg-amber-600 hover:bg-amber-500 text-white border-amber-500 cursor-pointer shadow'
                }`}
              >
                <Lock className="w-3.5 h-3.5" />
                <span>
<<<<<<< HEAD
                  {isFinalLocked ? 'FINAL (Terkunci)' : isMyKabiroLocked ? 'Terkunci' : 'Kunci'}
=======
                  {isFinalLocked
                    ? 'FINAL Rendal (Terkunci)'
                    : isMyKabiroLocked
                      ? 'FINAL Biro (Terkunci)'
                      : `Final${myKabiroBiroName ? ` (${myKabiroBiroName})` : ''}`}
>>>>>>> main
                </span>
              </button>
            )}
            <button
              onClick={() => {
                const next = !showAllPersonnel;
                setShowAllPersonnel(next);
                if (next) {
                  setSelectedDept(null);
                  setSelectedBiro(null);
                  setSelectedPerson(null);
                }
              }}
              className={`px-3 py-1.5 rounded-md text-xs font-bold border cursor-pointer transition flex items-center gap-1.5 ${
                showAllPersonnel
                  ? 'bg-slate-700 hover:bg-slate-600 text-white border-slate-600'
                  : 'bg-emerald-600 hover:bg-emerald-500 text-white border-emerald-500'
              }`}
              title="Tampilkan / sembunyikan peringkat KPI seluruh personel"
            >
              <Users className="w-3.5 h-3.5" />
              <span>{showAllPersonnel ? 'Tutup Personel' : `Lihat Semua Personel (${allPersons.length})`}</span>
            </button>
            <button onClick={loadData} title="Muat ulang data"
              className="p-1.5 bg-slate-800 hover:bg-slate-700 text-slate-300 rounded-md border border-slate-700 cursor-pointer transition">
              <RefreshCw className={`w-3.5 h-3.5 ${isLoading ? 'animate-spin' : ''}`} />
            </button>
            <button onClick={onLogout} className="px-3 py-1.5 text-xs bg-slate-800 hover:bg-rose-600/20 text-slate-300 hover:text-rose-300 rounded-md border border-slate-700 hover:border-rose-500/30 cursor-pointer transition">
              Keluar
            </button>
          </div>
        </div>
      </header>

      <main className="max-w-6xl mx-auto px-4 py-8 space-y-6">
        {/* Judul + filter */}
        <div className="relative border-b border-slate-800 pb-7 flex items-end justify-between flex-wrap gap-5">
          <div className="kpi-title-mark absolute right-0 top-[-1.5rem] text-[8rem] leading-none font-black text-amber-400/20 select-none pointer-events-none">KPI</div>
        <div className="relative z-10 flex items-start justify-between flex-wrap gap-3">
          <div>
            {/* Breadcrumb */}
            <div className="text-[11px] text-slate-500 flex items-center gap-1 flex-wrap mb-1">
              <button onClick={() => { setSelectedDept(null); setSelectedBiro(null); setSelectedPerson(null); }}
                className="hover:text-slate-300 cursor-pointer">Semua Departemen</button>
              {activeDept && (<>
                <ChevronRight className="w-3 h-3" />
                <button onClick={() => { setSelectedBiro(null); setSelectedPerson(null); }}
                  className="hover:text-slate-300 cursor-pointer">{activeDept.name}</button>
              </>)}
              {activeBiro && (<>
                <ChevronRight className="w-3 h-3" />
                <button onClick={() => setSelectedPerson(null)}
                  className="hover:text-slate-300 cursor-pointer">{activeBiro.name}</button>
              </>)}
              {activePerson && (<>
                <ChevronRight className="w-3 h-3" />
                <span className="text-slate-300">{activePerson.name}</span>
              </>)}
            </div>
            <h1 className="text-2xl font-extrabold text-white">{pageTitle}</h1>
            <p className="text-xs text-slate-400 mt-1">
              Pegawai organik · KPI = ({WEIGHT_A * 100}% × A Efisiensi JO) + ({WEIGHT_B * 100}% × B Release Drawing)
            </p>
          </div>
          <div className="flex items-center gap-2 flex-wrap">
            <select value={period} onChange={(e) => setPeriod(e.target.value)}
              className="px-3 py-1.5 bg-slate-800 border border-slate-700 rounded-lg text-xs text-white cursor-pointer">
              <option value="all">Semua periode</option>
              {periodOptions.map(p => <option key={p} value={p}>{periodLabel(p)} (Plan Finish)</option>)}
            </select>
            {legend.map(l => (
              <span key={l.label} className="kpi-legend-item" style={{ '--legend-color': l.color } as React.CSSProperties}>
                <span className="kpi-legend-mark" aria-hidden="true" />
                <span className="kpi-legend-label">{l.label}</span>
                <span className="kpi-legend-range">{l.range}</span>
              </span>
            ))}
          </div>
        </div>

        </div>

        {selectedDept && (
          <button onClick={goBack}
            className="kembali-button px-3 py-1 text-xs bg-slate-800 hover:bg-slate-700 rounded border border-slate-700 flex items-center gap-1 cursor-pointer">
            <ArrowLeft className="w-3.5 h-3.5" /> Kembali
          </button>
        )}

        {errorMsg && <div className="p-3 bg-rose-500/10 border border-rose-500/30 rounded-lg text-xs text-rose-300">{errorMsg}</div>}
        {isLoading && <div className="text-center py-12 text-slate-400 text-sm">Memuat data...</div>}

        {/* ===== LEVEL 1: SEMUA DEPARTEMEN ===== */}
        {!isLoading && !selectedDept && (
          <>
            <div className="grid grid-cols-1 lg:grid-cols-12 gap-5">
            <div className="lg:col-span-4 bg-slate-900 border border-slate-800 rounded-2xl p-5 flex flex-col items-center text-center gap-4">
              <Donut value={divisionKpi} size={150} color={getCategory(divisionKpi).color} text={fmt(divisionKpi, 0)} />
              <div className="space-y-1">
                <div className="text-xs text-slate-400">Rata-rata KPI seluruh divisi</div>
                <Pill score={divisionKpi} />
                <div className="text-[11px] text-slate-500">
                  {deptScores.length} departemen · {deptScores.reduce((s, d) => s + d.biros.length, 0)} biro · {allPersons.length} personel organik
                </div>
              </div>
            </div>
            <ProjectBarChart key="division" className="lg:col-span-8" title="KPI per proyek — Divisi Desain" rows={divisionProjects} />
            </div>

            {/* Panel Peringkat KPI Seluruh Personel Divisi Desain */}
            {showAllPersonnel && (
            <div className="bg-slate-900 border border-slate-800 rounded-2xl p-4 space-y-4">
              <div className="flex items-center justify-between flex-wrap gap-3">
                <div className="flex items-center gap-2.5">
                  <div className="p-2 bg-blue-500/10 text-blue-400 rounded-xl border border-blue-500/20">
                    <Users className="w-4 h-4" />
                  </div>
                  <div>
                    <h2 className="text-sm font-bold text-white">Peringkat KPI Personel ({allPersons.length} orang)</h2>
                  </div>
                </div>
                <div className="flex items-center gap-2 flex-wrap">
                  <input
                    type="text"
                    value={personnelSearch}
                    onChange={(e) => setPersonnelSearch(e.target.value)}
                    placeholder="Cari nama, biro, departemen..."
                    className="px-3 py-1.5 bg-slate-950 border border-slate-700 rounded-lg text-xs text-white focus:outline-none focus:border-blue-500 w-56"
                  />
                  <button
                    onClick={() => setPersonnelSortOrder(prev => (prev === 'desc' ? 'asc' : 'desc'))}
                    className="px-3 py-1.5 bg-blue-600 hover:bg-blue-500 text-white font-semibold text-xs rounded-lg flex items-center gap-1.5 cursor-pointer transition"
                    title="Balik urutan peringkat KPI"
                  >
                    <ArrowUpDown className="w-3.5 h-3.5" />
                    {personnelSortOrder === 'desc' ? 'Tertinggi → Terendah' : 'Terendah → Tertinggi'}
                  </button>
                  <button
                    onClick={exportPersonnelExcel}
                    className="px-3 py-1.5 bg-emerald-600/20 hover:bg-emerald-600/30 text-emerald-300 border border-emerald-500/30 font-semibold text-xs rounded-lg flex items-center gap-1.5 cursor-pointer transition"
                    title="Download Peringkat KPI ke file Excel (.xlsx)"
                  >
                    <FileSpreadsheet className="w-3.5 h-3.5" />
                    Export Excel
                  </button>
                  <button
                    onClick={exportPersonnelPdf}
                    className="px-3 py-1.5 bg-rose-600/20 hover:bg-rose-600/30 text-rose-300 border border-rose-500/30 font-semibold text-xs rounded-lg flex items-center gap-1.5 cursor-pointer transition"
                    title="Download Peringkat KPI ke file PDF (.pdf)"
                  >
                    <FileText className="w-3.5 h-3.5" />
                    Export PDF
                  </button>
                </div>
              </div>

              <div className="space-y-2 pt-2 border-t border-slate-800 max-h-[540px] overflow-y-auto pr-1">
                  {sortedAllPersons.length === 0 ? (
                    <div className="text-xs text-slate-500 italic py-6 text-center">Tidak ada personel yang cocok dengan pencarian.</div>
                  ) : (
                    sortedAllPersons.map((item, idx) => {
                      const p = item.person;
                      const cat = getCategory(p.kpi);
                      const descOnlyCount = p.cards.filter(c => !!(c as any).noJobcardDesc).length;
                      const realCardCount = p.cards.length - descOnlyCount;
                      return (
                        <div
                          key={`${item.deptId}-${item.biroId}-${p.name}`}
                          onClick={() => {
                            setSelectedDept(item.deptId);
                            setSelectedBiro(item.biroId);
                            setSelectedPerson(p.name);
                          }}
                          className="p-3 bg-slate-950 border border-slate-800 hover:border-blue-500 rounded-xl cursor-pointer transition space-y-2"
                        >
                          <div className="flex items-center justify-between gap-3 flex-wrap">
                            <div className="flex items-center gap-2.5 min-w-0">
                              <span className="w-7 h-7 rounded-lg bg-slate-900 border border-slate-800 text-slate-300 font-mono text-xs font-bold flex items-center justify-center shrink-0">
                                {idx + 1}
                              </span>
                              <div className="min-w-0">
                                <div className="font-semibold text-sm text-white truncate">{p.name}</div>
                                <div className="text-[11px] text-slate-400 truncate">
                                  {item.biroName} · <span className="text-slate-500">{item.deptName}</span>
                                </div>
                              </div>
                            </div>
                            <div className="flex items-center gap-3 shrink-0">
                              <span className="font-extrabold text-white text-sm">{fmt(p.kpi)}</span>
                              <Pill score={p.kpi} />
                              <ChevronRight className="w-4 h-4 text-slate-500" />
                            </div>
                          </div>
                          <div className="h-2 bg-slate-800 rounded-full overflow-hidden">
                            <div className="h-2 rounded-full" style={{ width: `${Math.max(0, Math.min(100, p.kpi ?? 0))}%`, background: cat.color }} />
                          </div>
                          <div className="text-[11px] text-slate-500">
                            A {fmt(p.a)}{p.a !== null && '%'} · B {fmt(p.b)}{p.b !== null && '%'}
                            {realCardCount > 0 && <span className="text-slate-400"> · {realCardCount} tugas</span>}
                            {p.cards.length === 0 && <span className="text-slate-600"> · belum ada penugasan</span>}
                            {realCardCount === 0 && descOnlyCount > 0 && <span className="text-slate-400"> · {descOnlyCount} deskripsi kegiatan</span>}
                            {realCardCount > 0 && descOnlyCount > 0 && <span className="text-slate-400"> · +{descOnlyCount} deskripsi kegiatan</span>}
                          </div>
                        </div>
                      );
                    })
                  )}
                </div>
              </div>
            )}

            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-4">
              {deptScores.map(d => (
                <div key={d.id} onClick={() => setSelectedDept(d.id)}
                  className="bg-slate-900 border border-slate-800 hover:border-blue-500 rounded-2xl p-5 cursor-pointer transition flex flex-col items-center gap-3">
                  <div className="w-full flex items-center justify-between gap-2">
                    <h3 className="font-bold text-sm text-white">{d.name}</h3>
                    <ChevronRight className="w-4 h-4 text-slate-500 shrink-0" />
                  </div>
                  <Donut value={d.kpi} size={130} color={getCategory(d.kpi).color} text={fmt(d.kpi, 0)} />
                  <Pill score={d.kpi} />
                  <div className="w-full grid grid-cols-4 text-center text-[11px] text-slate-400 pt-2 border-t border-slate-800">
                    <div><div className="font-bold text-slate-200">{fmt(d.a, 0)}{d.a !== null && '%'}</div>A</div>
                    <div><div className="font-bold text-slate-200">{fmt(d.b, 0)}{d.b !== null && '%'}</div>B</div>
                    <div><div className="font-bold text-slate-200">{d.biros.length}</div>Biro</div>
                    <div><div className="font-bold text-slate-200">{d.scored}/{d.personCount}</div>Terhitung</div>
                  </div>
                </div>
              ))}
            </div>
          </>
        )}

        {/* ===== LEVEL 2: SATU DEPARTEMEN -> DAFTAR BIRO ===== */}
        {!isLoading && activeDept && !selectedBiro && (
          <div className="grid grid-cols-1 lg:grid-cols-12 gap-5">
            <div className="lg:col-span-4 bg-slate-900 border border-slate-800 rounded-2xl p-5 flex flex-col items-center gap-4">
              <Donut value={activeDept.kpi} size={170} color={getCategory(activeDept.kpi).color} text={fmt(activeDept.kpi, 0)} />
              <Pill score={activeDept.kpi} />
              <div className="text-[11px] text-slate-400 text-center">
                Rata-rata KPI departemen · {activeDept.scored} dari {activeDept.personCount} personel terhitung
              </div>
              <div className="flex gap-6">
                <div className="text-center">
                  <Donut value={activeDept.a} size={80} color="#34d399" text={activeDept.a === null ? '—' : `${Math.round(activeDept.a)}%`} />
                  <div className="text-[11px] text-slate-400 mt-1">A · Efisiensi JO</div>
                </div>
                <div className="text-center">
                  <Donut value={activeDept.b} size={80} color="#fbbf24" text={activeDept.b === null ? '—' : `${Math.round(activeDept.b)}%`} />
                  <div className="text-[11px] text-slate-400 mt-1">B · Release Drawing</div>
                </div>
              </div>
            </div>

            <ProjectBarChart key={`dept-${activeDept.id}`} className="lg:col-span-8" title={`KPI per proyek — ${activeDept.name}`} rows={deptProjects} />

            <div className="lg:col-span-12 bg-slate-900 border border-slate-800 rounded-2xl p-5 space-y-3">
              <h2 className="text-sm font-bold text-white flex items-center gap-2">
                <Layers className="w-4 h-4 text-blue-400" /> Skor KPI per biro ({activeDept.biros.length})
              </h2>
              {activeDept.biros.length === 0 && (
                <div className="text-xs text-slate-500 italic py-4 text-center">Departemen ini belum memiliki biro.</div>
              )}
              {activeDept.biros.map(b => {
                const cat = getCategory(b.kpi);
                const bLock = getKabiroLockForBiro(b.name);
                return (
                  <div key={b.id} onClick={() => setSelectedBiro(b.id)}
                    className="p-3.5 bg-slate-950 border border-slate-800 hover:border-blue-500 rounded-xl cursor-pointer transition space-y-2.5 shadow-xs">
                    <div className="flex items-center justify-between gap-3">
                      <div className="flex items-center gap-2 flex-wrap">
                        <span className="font-bold text-sm text-white">{b.name}</span>
                        {bLock && (
<<<<<<< HEAD
                          <span className="inline-flex items-center gap-1.5">
                            <span
                              className="inline-flex items-center gap-1 px-2 py-0.5 rounded-full text-[10px] font-semibold bg-amber-500/15 text-amber-300 border border-amber-500/30"
                              title={`Dikunci oleh Kabiro ${bLock.lockedBy}`}
                            >
                              <Lock className="w-2.5 h-2.5" />
                              Dikunci Kabiro
                            </span>
                            {isRendal && !isFinalLocked && (
                              <button
                                type="button"
                                onClick={(e) => handleUnlockKabiroBiro(b.name, e)}
                                className="inline-flex items-center gap-1 px-2 py-0.5 rounded-full text-[10px] font-semibold bg-sky-500/15 hover:bg-sky-500/25 text-sky-300 border border-sky-500/30 cursor-pointer transition"
                                title={`Buka kunci Kabiro untuk ${b.name}`}
                              >
                                <Unlock className="w-2.5 h-2.5" />
                                Unlock
                              </button>
                            )}
=======
                          <span
                            className="inline-flex items-center gap-1 px-2 py-0.5 rounded-full text-[10px] font-semibold bg-amber-500/15 text-amber-300 border border-amber-500/30"
                            title={`Sudah di-Final oleh Kabiro ${bLock.lockedBy}`}
                          >
                            <Lock className="w-2.5 h-2.5" />
                            Final Kabiro
>>>>>>> main
                          </span>
                        )}
                      </div>
                      <div className="flex items-center gap-3">
                        <span className="font-extrabold text-sm text-white">{fmt(b.kpi)}</span>
                        <Pill score={b.kpi} />
                        <ChevronRight className="w-4 h-4 text-slate-400" />
                      </div>
                    </div>
                    <div className="h-2.5 bg-slate-800 rounded-full overflow-hidden">
                      <div className="h-2.5 rounded-full shadow-xs" style={{ width: `${b.kpi ?? 0}%`, background: cat.color }} />
                    </div>
                    <div className="text-xs text-slate-400 font-medium">
                      A {fmt(b.a)}{b.a !== null && '%'} · B {fmt(b.b)}{b.b !== null && '%'} · {b.scored}/{b.persons.length} personel terhitung
                      {b.persons.length === 0 && <span className="text-slate-500"> · belum ada anggota</span>}
                    </div>
                  </div>
                );
              })}
            </div>
          </div>
        )}

        {/* ===== LEVEL 3: SATU BIRO -> DAFTAR INDIVIDU ===== */}
        {!isLoading && activeBiro && !selectedPerson && (
          <div className="grid grid-cols-1 lg:grid-cols-12 gap-5">
            <div className="lg:col-span-5 bg-slate-900 border border-slate-800 rounded-2xl p-5 flex flex-col items-center gap-4">
              <Donut value={activeBiro.kpi} size={190} color={getCategory(activeBiro.kpi).color} text={fmt(activeBiro.kpi, 0)} />
              <Pill score={activeBiro.kpi} />
              <div className="text-[11px] text-slate-400">Rata-rata KPI biro · {activeBiro.scored} dari {activeBiro.persons.length} personel terhitung</div>
              <div className="flex gap-8">
                <div className="text-center">
                  <Donut value={activeBiro.a} size={90} color="#34d399" text={activeBiro.a === null ? '—' : `${Math.round(activeBiro.a)}%`} />
                  <div className="text-[11px] text-slate-400 mt-1">A · Efisiensi JO</div>
                </div>
                <div className="text-center">
                  <Donut value={activeBiro.b} size={90} color="#fbbf24" text={activeBiro.b === null ? '—' : `${Math.round(activeBiro.b)}%`} />
                  <div className="text-[11px] text-slate-400 mt-1">B · Release Drawing</div>
                </div>
              </div>
            </div>

            <ProjectBarChart key={`biro-${activeBiro.id}`} className="lg:col-span-7" title={`KPI per proyek — ${activeBiro.name}`} rows={biroProjects} />

            <div className="lg:col-span-12 bg-slate-900 border border-slate-800 rounded-2xl p-5 space-y-3">
              <div className="flex items-center justify-between gap-3 flex-wrap">
                <h2 className="text-sm font-bold text-white flex items-center gap-2"><Users className="w-4 h-4 text-blue-400" /> Skor KPI per personel ({activeBiro.persons.length})</h2>
                {isKabiro && isMyKabiroBiro(activeBiro.name) && (
                  <button
                    type="button"
                    onClick={handleLockKabiro}
                    disabled={isFinalLocked || isMyKabiroLocked}
                    className={`px-3 py-1.5 text-xs font-bold rounded-md border flex items-center gap-1.5 transition ${
                      isFinalLocked
                        ? 'bg-rose-500/15 text-rose-300 border-rose-500/40 cursor-not-allowed'
                        : isMyKabiroLocked
                          ? 'bg-amber-500/15 text-amber-300 border-amber-500/40 cursor-not-allowed'
                          : 'bg-amber-600 hover:bg-amber-500 text-white border-amber-500 cursor-pointer shadow'
                    }`}
                    title={
                      isFinalLocked
                        ? 'Sudah di-Final oleh Rendal'
                        : isMyKabiroLocked
                          ? `Biro ini sudah Anda Final (${myKabiroLockEntry?.lockedBy || user.nama})`
                          : `Tandai KPI ${activeBiro.name} sebagai Final`
                    }
                  >
                    <Lock className="w-3.5 h-3.5" />
                    <span>
                      {isFinalLocked ? 'FINAL Rendal (Terkunci)' : isMyKabiroLocked ? 'FINAL Biro (Terkunci)' : 'Final Biro Ini'}
                    </span>
                  </button>
                )}
                {isKabiro && !isMyKabiroBiro(activeBiro.name) && (
                  <span className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-lg text-[11px] font-medium bg-slate-800 text-slate-400 border border-slate-700">
                    <Lock className="w-3 h-3" />
                    Hanya lihat (Bukan Biro Anda)
                  </span>
                )}
              </div>
              {activeBiro.persons.length === 0 && (
                <div className="text-xs text-slate-500 italic py-4 text-center">Belum ada anggota di biro ini.</div>
              )}
              {activeBiro.persons.map(p => {
                const cat = getCategory(p.kpi);
                // Hitung berapa kartu yang hanya berisi deskripsi (tanpa jobcard)
                const descOnlyCount = p.cards.filter(c => !!(c as any).noJobcardDesc).length;
                const realCardCount = p.cards.length - descOnlyCount;
                return (
                  <div key={p.name} onClick={() => setSelectedPerson(p.name)}
                    className="p-3.5 bg-slate-950 border border-slate-800 hover:border-blue-500 rounded-xl cursor-pointer transition space-y-2.5 shadow-xs">
                    <div className="flex items-center justify-between gap-3">
                      <span className="font-bold text-sm text-white">{p.name}</span>
                      <div className="flex items-center gap-3">
                        <span className="font-extrabold text-sm text-white">{fmt(p.kpi)}</span>
                        <Pill score={p.kpi} />
                      </div>
                    </div>
                    <div className="h-2.5 bg-slate-800 rounded-full overflow-hidden">
                      <div className="h-2.5 rounded-full shadow-xs" style={{ width: `${p.kpi ?? 0}%`, background: cat.color }} />
                    </div>
                    <div className="text-xs text-slate-400 font-medium">
                      A {fmt(p.a)}{p.a !== null && '%'} · B {fmt(p.b)}{p.b !== null && '%'}
                      {p.cards.length === 0 && <span className="text-slate-500"> · belum ada penugasan</span>}
                      {realCardCount === 0 && descOnlyCount > 0 && <span className="text-slate-300"> · {descOnlyCount} deskripsi kegiatan (belum ada Jobcard)</span>}
                      {realCardCount > 0 && descOnlyCount > 0 && <span className="text-slate-300"> · +{descOnlyCount} deskripsi kegiatan</span>}
                      {p.pendingCount > 0 && <span className="text-rose-400 font-semibold"> · {p.pendingCount} menunggu Planner</span>}
                    </div>
                  </div>
                );
              })}
            </div>
          </div>
        )}

        {/* ===== LEVEL 4: SATU INDIVIDU ===== */}
        {!isLoading && activePerson && (
          <div className="space-y-5">
            <div className="grid grid-cols-1 sm:grid-cols-3 gap-4">
              <div className="bg-slate-900 border border-slate-800 rounded-2xl p-5 flex flex-col items-center gap-2 text-center">
                <Donut value={activePerson.a} size={130} color="#34d399" text={activePerson.a === null ? '—' : `${Math.round(activePerson.a)}%`} />
                <div className="text-xs font-bold text-white">A · Efisiensi JO</div>
                <div className="text-[11px] text-slate-400">
                  {activePerson.a === null
                    ? 'Belum ada jobcard dengan Plan JO & Release Date'
                    : 'Klik Drawing / Non Drawing untuk detail tiap jobcard'}
                </div>
                {(activePerson.efisiensiDrawingCount > 0 || activePerson.efisiensiNonDrawingCount > 0) && (
                  <div className="w-full pt-2.5 mt-1 border-t border-slate-800 grid grid-cols-2 gap-2.5">
                    <button
                      type="button"
                      onClick={() => setEfisiensiDetailModal({
                        kind: 'drawing',
                        personName: activePerson.name,
                        items: activePerson.efisiensiCardDetails.filter(d => d.isDrawing),
                      })}
                      className="bg-slate-950 border border-slate-800 hover:border-emerald-500/60 hover:bg-emerald-500/5 rounded-xl px-3 py-2.5 transition cursor-pointer text-center"
                      title="Klik untuk melihat detail nilai Efisiensi JO tiap jobcard Drawing"
                    >
                      <div className="text-slate-400 text-xs font-semibold">Drawing</div>
                      <div className="font-mono text-xl font-extrabold text-emerald-400 mt-0.5">
                        {activePerson.efisiensiDrawingPct !== null ? `${Math.round(activePerson.efisiensiDrawingPct * 10) / 10}%` : '-'}
                      </div>
                      <div className="text-xs text-slate-500 font-mono mt-0.5">
                        {activePerson.efisiensiDrawingCount} item · Detail
                      </div>
                    </button>
                    <button
                      type="button"
                      onClick={() => setEfisiensiDetailModal({
                        kind: 'non-drawing',
                        personName: activePerson.name,
                        items: activePerson.efisiensiCardDetails.filter(d => !d.isDrawing),
                      })}
                      className="bg-slate-950 border border-slate-800 hover:border-teal-500/60 hover:bg-teal-500/5 rounded-xl px-3 py-2.5 transition cursor-pointer text-center"
                      title="Klik untuk melihat detail nilai Efisiensi JO tiap jobcard Non Drawing"
                    >
                      <div className="text-slate-400 text-xs font-semibold">Non Drawing</div>
                      <div className="font-mono text-xl font-extrabold text-teal-400 mt-0.5">
                        {activePerson.efisiensiNonDrawingPct !== null ? `${Math.round(activePerson.efisiensiNonDrawingPct * 10) / 10}%` : '-'}
                      </div>
                      <div className="text-xs text-slate-500 font-mono mt-0.5">
                        {activePerson.efisiensiNonDrawingCount} item · Detail
                      </div>
                    </button>
                  </div>
                )}
              </div>
              <div className="bg-slate-900 border border-slate-800 rounded-2xl p-5 flex flex-col items-center gap-2 text-center">
                <Donut value={activePerson.b} size={130} color="#fbbf24" text={activePerson.b === null ? '—' : `${Math.round(activePerson.b)}%`} />
                <div className="text-xs font-bold text-white">B · Release Drawing</div>
                <div className="text-[11px] text-slate-400">
                  {activePerson.targetRev0 === 0
                    ? 'Belum ada drawing dalam daftar'
                    : (activePerson.releaseDrawingPct !== null && activePerson.nonReleaseDrawingPct !== null
                        ? 'Rata-rata Drawing & Non Drawing'
                        : `${activePerson.onTimeRev0} dari ${activePerson.targetRev0} total item sudah release`)}
                </div>
                {activePerson.targetRev0 > 0 && (
                  <div className="w-full pt-2.5 mt-1 border-t border-slate-800 grid grid-cols-2 gap-2.5">
                    <button
                      type="button"
                      onClick={() => setReleaseDetailModal({
                        kind: 'drawing',
                        personName: activePerson.name,
                        items: activePerson.releaseCardDetails.filter(d => d.isDrawing),
                      })}
                      className="bg-slate-950 border border-slate-800 hover:border-amber-500/60 hover:bg-amber-500/5 rounded-xl px-3 py-2.5 transition cursor-pointer text-center"
                      title="Klik untuk melihat detail status Release tiap jobcard Drawing"
                    >
                      <div className="text-slate-400 text-xs font-semibold">Drawing</div>
                      <div className="font-mono text-xl font-extrabold text-amber-400 mt-0.5">
                        {activePerson.releaseDrawingPct !== null ? `${Math.round(activePerson.releaseDrawingPct * 10) / 10}%` : '-'}
                      </div>
                      <div className="text-xs text-slate-500 font-mono mt-0.5">
                        {activePerson.releaseDrawingReleased}/{activePerson.releaseDrawingTotal} · Detail
                      </div>
                    </button>
                    <button
                      type="button"
                      onClick={() => setReleaseDetailModal({
                        kind: 'non-drawing',
                        personName: activePerson.name,
                        items: activePerson.releaseCardDetails.filter(d => !d.isDrawing),
                      })}
                      className="bg-slate-950 border border-slate-800 hover:border-purple-500/60 hover:bg-purple-500/5 rounded-xl px-3 py-2.5 transition cursor-pointer text-center"
                      title="Klik untuk melihat detail status Release tiap jobcard Non Drawing"
                    >
                      <div className="text-slate-400 text-xs font-semibold">Non Drawing</div>
                      <div className="font-mono text-xl font-extrabold text-purple-400 mt-0.5">
                        {activePerson.nonReleaseDrawingPct !== null ? `${Math.round(activePerson.nonReleaseDrawingPct * 10) / 10}%` : '-'}
                      </div>
                      <div className="text-xs text-slate-500 font-mono mt-0.5">
                        {activePerson.nonReleaseDrawingReleased}/{activePerson.nonReleaseDrawingTotal} · Detail
                      </div>
                    </button>
                  </div>
                )}
              </div>
              <div className="bg-slate-900 border border-slate-800 rounded-2xl p-5 flex flex-col items-center gap-2 text-center">
                <Donut value={activePerson.kpi} size={130} color={getCategory(activePerson.kpi).color} text={fmt(activePerson.kpi, 0)} />
                <div className="text-xs font-bold text-white">Skor KPI Individual</div>
                <Pill score={activePerson.kpi} />
                {activePerson.kpi === null && <div className="text-[11px] text-slate-400">Menunggu data A dan B</div>}
              </div>
            </div>

            {/* Rincian Penilaian Efisiensi JO Bulanan */}
            {activePerson.monthlyEfisiensi.length > 0 && (
              <div className="bg-slate-900/90 border border-slate-800/80 rounded-2xl p-5 space-y-3.5 shadow-sm kpi-eff-table-card">
                <div className="flex items-center justify-between flex-wrap gap-2">
                  <div>
                    <h2 className="text-sm font-bold text-slate-100 tracking-wide">Rincian Penilaian Efisiensi JO Bulanan</h2>
                    <p className="text-xs text-slate-400 mt-0.5">
                      x = Plan JO - Real JO → Klasifikasi (y) × (Release = 1 / Belum Release = Error) × Ts Bulanan (Hold = Progress × Ts)
                    </p>
                  </div>
                  <div className="flex items-center gap-2 flex-wrap text-[11px] text-slate-300">
                    <span className="px-2 py-0.5 rounded bg-emerald-500/15 text-emerald-300 border border-emerald-500/30 font-medium kpi-eff-legend kpi-eff-legend-green">x &gt; 0: 130%</span>
                    <span className="px-2 py-0.5 rounded bg-blue-500/15 text-blue-300 border border-blue-500/30 font-medium kpi-eff-legend kpi-eff-legend-blue">x = 0: 100%</span>
                    <span className="px-2 py-0.5 rounded bg-amber-500/15 text-amber-300 border border-amber-500/30 font-medium kpi-eff-legend kpi-eff-legend-amber">-56 ≤ x ≤ -1: 80%</span>
                    <span className="px-2 py-0.5 rounded bg-rose-500/15 text-rose-300 border border-rose-500/30 font-medium kpi-eff-legend kpi-eff-legend-rose">x ≤ -57: 69%</span>
                    <span className="px-2 py-0.5 rounded bg-purple-500/15 text-purple-300 border border-purple-500/30 font-medium kpi-eff-legend kpi-eff-legend-purple">Hold: Score × TS</span>
                  </div>
                </div>
                <div className="overflow-x-auto">
                  <table className="w-full text-left text-xs kpi-eff-table">
                    <thead>
                      <tr className="border-b border-slate-700/80 bg-slate-950/60 text-slate-200 font-semibold kpi-eff-header">
                        <th rowSpan={2} className="py-2.5 px-3 align-middle font-semibold">Bulan</th>
                        <th rowSpan={2} className="py-2.5 px-3 text-center align-middle font-semibold">Jumlah Jobcard</th>
                        <th rowSpan={2} className="py-2.5 px-3 text-right align-middle font-semibold">Tidak Overtime</th>
                        <th rowSpan={2} className="py-2.5 px-3 text-right align-middle font-semibold">Overtime</th>
                        <th rowSpan={2} className="py-2.5 px-3 text-right align-middle font-semibold">Nilai Ts</th>
                        <th colSpan={2} className="py-2 px-3 text-center border-l border-slate-700/80 text-emerald-300 font-semibold bg-emerald-950/20 kpi-eff-hdr-green">Hasil Efisiensi JO</th>
                        <th colSpan={2} className="py-2 px-3 text-center border-l border-slate-700/80 text-amber-300 font-semibold bg-amber-950/20 kpi-eff-hdr-amber">Release Drawing</th>
                      </tr>
                      <tr className="border-b border-slate-700/80 bg-slate-950/40 text-slate-300 text-[11px] font-medium">
                        <th className="py-2 px-3 text-right border-l border-slate-700/80">Drawing</th>
                        <th className="py-2 px-3 text-right">Non Drawing</th>
                        <th className="py-2 px-3 text-right border-l border-slate-700/80">Drawing</th>
                        <th className="py-2 px-3 text-right">Non Drawing</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-800">
                      {activePerson.monthlyEfisiensi.map(row => (
                        <tr key={row.month} className="hover:bg-slate-900/40 transition-colors kpi-eff-row">
                          <td className="py-2.5 px-3 font-semibold text-white kpi-eff-month">{row.month}</td>
                          <td className="py-2.5 px-3 text-center font-mono text-slate-200 kpi-eff-cell">{row.cardCount}</td>
                          <td className="py-2.5 px-3 text-right font-mono text-sky-300 font-medium kpi-eff-cell">
                            {row.regAcc !== null ? `${Math.round(row.regAcc * 10) / 10}%` : '-'}
                          </td>
                          <td className="py-2.5 px-3 text-right font-mono text-purple-300 font-medium kpi-eff-cell">
                            {row.otAcc !== null ? `${Math.round(row.otAcc * 10) / 10}%` : '-'}
                          </td>
                          <td className="py-2.5 px-3 text-right font-mono font-semibold text-indigo-300 kpi-eff-cell">
                            {row.tsScore !== null ? `${Math.round(row.tsScore * 10) / 10}%` : '— (belum ada TS)'}
                          </td>
                          <td className="py-2.5 px-3 text-right font-mono font-bold text-emerald-300 border-l border-slate-800/80 bg-emerald-950/10 kpi-eff-score-green">
                            {row.drawingFinalScore !== null ? `${Math.round(row.drawingFinalScore * 10) / 10}%` : '-'}
                          </td>
                          <td className="py-2.5 px-3 text-right font-mono font-bold text-teal-300 bg-teal-950/10 kpi-eff-score-teal">
                            {row.nonDrawingFinalScore !== null ? `${Math.round(row.nonDrawingFinalScore * 10) / 10}%` : '-'}
                          </td>
                          <td className="py-2.5 px-3 text-right font-mono font-bold text-amber-300 border-l border-slate-800/80 bg-amber-950/10 kpi-eff-release-amber">
                            {row.releaseDrawingPct !== null ? (
                              <span>
                                {Math.round(row.releaseDrawingPct * 10) / 10}%{' '}
                                <span className="text-xs font-normal text-slate-400 kpi-eff-sub">
                                  ({row.releaseDrawingReleased}/{row.releaseDrawingTotal})
                                </span>
                              </span>
                            ) : '-'}
                          </td>
                          <td className="py-2.5 px-3 text-right font-mono font-bold text-cyan-300 bg-cyan-950/10 kpi-eff-release-cyan">
                            {row.nonReleaseDrawingPct !== null ? (
                              <span>
                                {Math.round(row.nonReleaseDrawingPct * 10) / 10}%{' '}
                                <span className="text-xs font-normal text-slate-400 kpi-eff-sub">
                                  ({row.nonReleaseDrawingReleased}/{row.nonReleaseDrawingTotal})
                                </span>
                              </span>
                            ) : '-'}
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            )}

            {/* Rincian per proyek */}
            {(() => {
              const valid = activePerson.cards.filter(c => !REQUIRE_JOBCARD_CODE || c.kodeJc.trim() !== '');
              const map = new Map<string, { project: string; plan: number; real: number; total: number; released: number; cards: JobCardRow[] }>();
              valid.forEach(c => {
                const k = c.project || '(tanpa proyek)';
                if (!map.has(k)) map.set(k, { project: k, plan: 0, real: 0, total: 0, released: 0, cards: [] });
                const r = map.get(k)!;
                r.cards.push(c);
                if (!(c as any).noJobcardDesc) {
                  r.total += 1;
                  if (c.release !== '') r.released += 1;
                }
                if (c.plannedJo > 0 && c.realJo > 0 && (!A_ONLY_FROM_RELEASED || c.release !== '') && (!A_ONLY_REV0 || Number(c.rev) === 0)) {
                  r.plan += c.plannedJo;
                  r.real += c.realJo;
                }
              });
              const rows = Array.from(map.values()).sort((x, y) => x.project.localeCompare(y.project));
              const personTsMonths = getPersonMonthlyTimesheet(activePerson.name, timesheetAllData);
              if (rows.length === 0 && personTsMonths.length === 0) return null;
              const maxJo = Math.max(1, ...rows.flatMap(r => [r.plan, r.real]));
              return (
                <div className="bg-slate-900 border border-slate-800 rounded-2xl p-5 space-y-4">
                  <div className="flex items-center justify-between flex-wrap gap-2">
                    <h2 className="text-sm font-bold text-white">Rincian per proyek ({rows.length})</h2>
                    <div className="flex items-center gap-4 text-xs font-semibold text-slate-300">
                      <span className="flex items-center gap-1.5"><i className="w-3 h-3 rounded-sm inline-block" style={{ background: '#a78bfa' }} /> Plan JO</span>
                      <span className="flex items-center gap-1.5"><i className="w-3 h-3 rounded-sm inline-block" style={{ background: '#34d399' }} /> Real JO</span>
                      <span className="flex items-center gap-1.5"><i className="w-3 h-3 rounded-sm inline-block" style={{ background: '#fbbf24' }} /> Release</span>
                    </div>
                  </div>
                  {rows.length > 0 ? (
                    <div className="space-y-3">
                      {rows.map(r => {
                        const ps = scorePerson(activePerson.name, activePerson.biro, r.cards, timesheetAllData);
                        const eff = ps.a;
                        const relPct = r.total ? (r.released / r.total) * 100 : 0;
                        return (
                          <div key={r.project} className="space-y-2">
                          <div onClick={() => toggleProject(r.project)}
                            className="grid grid-cols-12 gap-3 items-center text-xs cursor-pointer hover:bg-slate-950/60 rounded-lg p-1.5 -m-1.5 transition">
                            <div className="col-span-12 sm:col-span-2 font-mono font-bold text-emerald-400 flex items-center gap-1">
                              <ChevronRight className={`w-3.5 h-3.5 text-slate-500 transition-transform ${expandedProjects[r.project] ? 'rotate-90 text-blue-400' : ''}`} />
                              {r.project}
                              <span className="text-[10px] font-normal text-slate-500">({r.total})</span>
                              <span className="inline-flex items-center justify-center text-[10px] font-semibold px-2 py-0.5 rounded-full text-white ml-1 shadow-xs" style={{ background: getCategory(ps.kpi).color }}>
                                KPI {fmt(ps.kpi, 0)}
                              </span>
                            </div>
                            <div className="col-span-12 sm:col-span-6 space-y-1">
                              <div className="flex items-center gap-2">
                                <div className="flex-1 h-2.5 bg-slate-800 rounded-full overflow-hidden">
                                  <div className="h-2.5 rounded-full" style={{ width: `${(r.plan / maxJo) * 100}%`, background: '#a78bfa' }} />
                                </div>
                                <span className="w-14 text-right font-mono text-violet-300">{r.plan ? Math.round(r.plan * 100) / 100 : '-'}</span>
                              </div>
                              <div className="flex items-center gap-2">
                                <div className="flex-1 h-2.5 bg-slate-800 rounded-full overflow-hidden">
                                  <div className="h-2.5 rounded-full" style={{ width: `${(r.real / maxJo) * 100}%`, background: '#34d399' }} />
                                </div>
                                <span className="w-14 text-right font-mono text-emerald-400">{r.real ? Math.round(r.real * 100) / 100 : '-'}</span>
                              </div>
                            </div>
                            <div className="col-span-6 sm:col-span-1 text-center">
                              <div className="font-bold text-slate-200">{eff === null ? '—' : `${Math.round(eff)}%`}</div>
                              <div className="text-[10px] text-slate-500">A</div>
                            </div>
                            <div className="col-span-6 sm:col-span-3 space-y-1">
                              <div className="h-2.5 bg-slate-800 rounded-full overflow-hidden">
                                <div className="h-2.5 rounded-full" style={{ width: `${relPct}%`, background: '#fbbf24' }} />
                              </div>
                              <div className="text-[10px] text-slate-400 font-mono">{r.released}/{r.total} release</div>
                            </div>
                          </div>

                          {expandedProjects[r.project] && (
                            <div className="ml-4 pl-3 border-l border-slate-700 space-y-2">
                              {(() => {
                                const maxCard = Math.max(1, ...r.cards.flatMap(c => [c.plannedJo, c.realJo]));
                                return r.cards.map(c => {
                                  const st = cardStatus(c);
                                  const isDescOnly = !!(c as any).noJobcardDesc;
                                  return (
                                    <div key={c.id} className={`p-3 bg-slate-950 border rounded-xl space-y-2 text-xs shadow-xs ${isDescOnly ? 'border-slate-700/50 opacity-90' : 'border-slate-800'}`}>
                                      <div className="flex items-start justify-between gap-3">
                                        <div className="text-slate-100 font-medium">{c.taskName || '-'}</div>
                                        <div className="flex items-center gap-2 shrink-0">
                                          {!isDescOnly && <span className="font-mono text-[10px] text-slate-400 px-1.5 py-0.5 rounded bg-slate-900 border border-slate-800">Rev {c.rev}</span>}
                                          <span className={`text-[10px] font-bold px-2 py-0.5 rounded-full ${st.cls}`}>{st.text}</span>
                                        </div>
                                      </div>
                                      {!isDescOnly && (
                                        <>
                                          <div className="flex items-center gap-2">
                                            <div className="flex-1 h-2 bg-slate-800 rounded-full overflow-hidden">
                                              <div className="h-2 rounded-full" style={{ width: `${(c.plannedJo / maxCard) * 100}%`, background: '#a78bfa' }} />
                                            </div>
                                            <span className="w-12 text-right font-mono text-violet-300">{c.plannedJo || '-'}</span>
                                          </div>
                                          <div className="flex items-center gap-2">
                                            <div className="flex-1 h-2 bg-slate-800 rounded-full overflow-hidden">
                                              <div className="h-2 rounded-full" style={{ width: `${(c.realJo / maxCard) * 100}%`, background: '#34d399' }} />
                                            </div>
                                            <span className="w-12 text-right font-mono text-emerald-400">{c.realJo ? Math.round(c.realJo * 100) / 100 : '-'}</span>
                                          </div>
                                          <div className="text-[10px] text-slate-500 font-mono">
                                            {c.kodeJc} · Plan Finish {formatDisplayDate(c.endDate)} · Release {formatDisplayDate(c.release)}
                                          </div>
                                        </>
                                      )}
                                      {isDescOnly && c.realJo > 0 && (
                                        <div className="text-[10px] text-slate-500 font-mono">
                                          Real JO: {Math.round(c.realJo * 100) / 100} jam
                                          {c.release && ` · Drawing release: ${formatDisplayDate(c.release)}`}
                                        </div>
                                      )}
                                    </div>
                                  );
                                });
                              })()}
                            </div>
                          )}
                          </div>
                        );
                      })}
                    </div>
                  ) : (
                    <div className="text-xs text-slate-500 italic py-1">Belum ada penugasan proyek pada periode terpilih.</div>
                  )}

                  {/* Section: Accomplishment Timesheet Bulanan */}
                  <div className="pt-4 border-t border-slate-800 space-y-3">
                    <div className="flex items-center justify-between flex-wrap gap-2">
                      <div>
                        <div className="text-sm font-bold text-white flex items-center gap-1.5">
                          <Clock className="w-4 h-4 text-emerald-400" />
                          Accomplishment Timesheet Bulanan
                        </div>
                        <div className="text-xs text-slate-400">
                          Klik batang diagram untuk melihat detail jam/hari kerja
                        </div>
                      </div>
                      <div className="flex items-center gap-4 text-xs sm:text-sm font-semibold text-slate-200">
                        <span className="flex items-center gap-1.5"><span className="w-3 h-3 rounded-full bg-sky-500 inline-block" /> Tidak Overtime</span>
                        <span className="flex items-center gap-1.5"><span className="w-3 h-3 rounded-full bg-purple-500 inline-block" /> Overtime</span>
                      </div>
                    </div>

                    {personTsMonths.length === 0 ? (
                      <div className="text-xs text-slate-500 italic py-1">
                        Belum ada data timesheet bulanan untuk {activePerson.name}. Gunakan tombol <b>Folder Timesheet</b> di Data Master untuk mengimpor folder bulan.
                      </div>
                    ) : (
                      <div className="bg-slate-950 border border-slate-800/80 rounded-xl p-4">
                        <div className="relative flex">
                          {/* Sumbu Y (12rem tinggi plot) */}
                          <div className="flex flex-col justify-between h-48 pr-2 text-xs font-mono text-slate-500 text-right w-11 shrink-0">
                            <span>100%</span><span>75%</span><span>50%</span><span>25%</span><span>0%</span>
                          </div>
                          <div className="relative flex-1 overflow-x-auto">
                            {/* Garis bantu horizontal (12rem tinggi plot) */}
                            <div className="absolute inset-x-0 top-0 h-48 flex flex-col justify-between pointer-events-none">
                              {[0, 1, 2, 3, 4].map(i => <div key={i} className="border-t border-dashed border-slate-800" />)}
                            </div>
                            {/* Area batang: tinggi plot 12rem. Label nilai (0%) di atas garis dasar dengan margin aman */}
                            <div className="relative flex items-end gap-5 h-48 px-2 min-w-max">
                              {personTsMonths.map(pm => {
                                const reg = pm.regular;
                                const ot = pm.overtime;
                                const barH = (v: number) => `${Math.max(2, Math.min(100, v))}%`;
                                return (
                                  <div key={pm.month} className="flex items-end gap-2 h-full min-w-[68px] justify-center">
                                    {/* Bar Tidak Overtime */}
                                    <div className="flex flex-col items-center justify-end h-full w-7">
                                      {reg ? (
                                        <div className="relative w-full" style={{ height: barH(reg.accomplishment) }}>
                                          {reg.accomplishment > 0 ? (
                                            <span className="absolute -top-6 left-1/2 -translate-x-1/2 whitespace-nowrap text-[11px] font-mono font-bold text-sky-300 kpi-ts-value-regular">{Math.round(reg.accomplishment * 10) / 10}%</span>
                                          ) : (
                                            <span className="absolute -bottom-5 left-1/2 -translate-x-1/2 whitespace-nowrap text-[10px] font-mono font-bold text-sky-400 kpi-ts-value-regular">0%</span>
                                          )}
                                          <button
                                            type="button"
                                            onClick={() => setTimesheetDetailModal({
                                              month: pm.month,
                                              personName: activePerson.name,
                                              kind: 'regular',
                                              accomplishment: reg.accomplishment,
                                              expectedTs: reg.expectedTotalTimesheet,
                                              totalTs: reg.totalOfTimesheet,
                                            })}
                                            title={`${pm.month} · Tidak Overtime ${Math.round(reg.accomplishment * 10) / 10}% — klik untuk detail`}
                                            className="w-full h-full min-h-0 rounded-t bg-sky-500 hover:bg-sky-400 transition cursor-pointer" />
                                        </div>
                                      ) : (
                                        <span className="text-[11px] text-slate-500 font-mono pb-1">-</span>
                                      )}
                                    </div>
                                    {/* Bar Overtime */}
                                    <div className="flex flex-col items-center justify-end h-full w-7">
                                      {ot ? (
                                        <div className="relative w-full" style={{ height: barH(ot.accomplishment) }}>
                                          {ot.accomplishment > 0 ? (
                                            <span className="absolute -top-6 left-1/2 -translate-x-1/2 whitespace-nowrap text-[11px] font-mono font-bold text-purple-300 kpi-ts-value-overtime">{Math.round(ot.accomplishment * 10) / 10}%</span>
                                          ) : (
                                            <span className="absolute -bottom-5 left-1/2 -translate-x-1/2 whitespace-nowrap text-[10px] font-mono font-bold text-purple-400 kpi-ts-value-overtime">0%</span>
                                          )}
                                          <button
                                            type="button"
                                            onClick={() => setTimesheetDetailModal({
                                              month: pm.month,
                                              personName: activePerson.name,
                                              kind: 'overtime',
                                              accomplishment: ot.accomplishment,
                                              otHours: ot.totalOvertimeHours,
                                              tsHours: ot.totalTimesheetHours,
                                            })}
                                            title={`${pm.month} · Overtime ${Math.round(ot.accomplishment * 10) / 10}% — klik untuk detail`}
                                            className="w-full h-full min-h-0 rounded-t bg-purple-500 hover:bg-purple-400 transition cursor-pointer" />
                                        </div>
                                      ) : (
                                        <span className="text-[11px] text-slate-500 font-mono pb-1">-</span>
                                      )}
                                    </div>
                                  </div>
                                );
                              })}
                            </div>
                            {/* Label bulan (sumbu X) — Diletakkan langsung di bawah baseline (hanya padding kecil) */}
                            <div className="flex gap-5 px-2 pt-2 border-t border-slate-700 min-w-max">
                              {personTsMonths.map(pm => (
                                <div key={pm.month} className="min-w-[68px] text-center text-xs font-semibold text-slate-300 kpi-ts-month">{pm.month}</div>
                              ))}
                            </div>
                          </div>
                        </div>
                      </div>
                    )}
                  </div>
                </div>
              );
            })()}

            <div className="bg-slate-900 border border-slate-800 rounded-2xl p-5 space-y-4">
              <div className="flex items-center justify-between gap-3 flex-wrap">
                <h2 className="text-sm font-bold text-white">Data pekerjaan ({activePerson.cards.length})</h2>
                {isFinalLocked ? (
                  <span className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-lg text-[11px] font-semibold bg-rose-500/15 text-rose-300 border border-rose-500/30">
                    <Lock className="w-3 h-3" />
                    FINAL — Terkunci untuk Rendal &amp; Kabiro
                  </span>
<<<<<<< HEAD
                ) : getKabiroLockForBiro(activePerson.biro) ? (
                  <div className="inline-flex items-center gap-2 flex-wrap">
                    <span className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-lg text-[11px] font-semibold bg-amber-500/15 text-amber-300 border border-amber-500/30">
                      <Lock className="w-3 h-3" />
                      {isRendal
                        ? `Dikunci Kabiro (${getKabiroLockForBiro(activePerson.biro)?.lockedBy}) — Rendal tetap dapat mengedit`
                        : `Terkunci oleh Kabiro (${getKabiroLockForBiro(activePerson.biro)?.lockedBy})`}
                    </span>
                    {isRendal && (
                      <button
                        type="button"
                        onClick={() => handleUnlockKabiroBiro(activePerson.biro)}
                        className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg text-[11px] font-semibold bg-sky-500/15 hover:bg-sky-500/25 text-sky-300 border border-sky-500/30 cursor-pointer transition"
                        title={`Buka kunci Kabiro untuk ${activePerson.biro}`}
                      >
                        <Unlock className="w-3 h-3" />
                        Unlock Kabiro
                      </button>
                    )}
                  </div>
                ) : isKabiro && isMyKabiroLocked ? (
                  <span className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-lg text-[11px] font-semibold bg-amber-500/15 text-amber-300 border border-amber-500/30">
                    <Lock className="w-3 h-3" />
                    Terkunci — Anda sudah mengunci penilaian KPI
=======
                ) : isKabiro && !isMyKabiroBiro(activePerson.biro) ? (
                  <span className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-lg text-[11px] font-medium bg-slate-800 text-slate-400 border border-slate-700">
                    <Lock className="w-3 h-3" />
                    Hanya lihat (Bukan Biro Anda)
                  </span>
                ) : getKabiroLockForBiro(activePerson.biro) ? (
                  <span className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-lg text-[11px] font-semibold bg-amber-500/15 text-amber-300 border border-amber-500/30">
                    <Lock className="w-3 h-3" />
                    {isRendal
                      ? `Sudah di-Final Kabiro (${getKabiroLockForBiro(activePerson.biro)?.lockedBy}) — Rendal tetap dapat mengedit`
                      : `FINAL Biro oleh Kabiro (${getKabiroLockForBiro(activePerson.biro)?.lockedBy}) — Terkunci`}
                  </span>
                ) : isKabiro && isMyKabiroBiro(activePerson.biro) && !isMyKabiroLocked ? (
                  <button
                    type="button"
                    onClick={handleLockKabiro}
                    className="px-3 py-1.5 text-xs font-bold rounded-md border flex items-center gap-1.5 transition bg-amber-600 hover:bg-amber-500 text-white border-amber-500 cursor-pointer shadow"
                    title={`Tandai KPI ${activePerson.biro} sebagai Final`}
                  >
                    <Lock className="w-3.5 h-3.5" />
                    <span>Final Biro Ini</span>
                  </button>
                ) : isKabiro && isMyKabiroLocked ? (
                  <span className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-lg text-[11px] font-semibold bg-amber-500/15 text-amber-300 border border-amber-500/30">
                    <Lock className="w-3 h-3" />
                    FINAL Biro — Anda sudah melakukan Final
>>>>>>> main
                  </span>
                ) : null}
              </div>
              {activePerson.cards.length === 0 ? (
                <div className="py-6 text-center text-xs text-slate-500 italic">Belum ada penugasan pada periode terpilih.</div>
              ) : (() => {
                const canEditPerson = canEditBiro(activePerson.biro);
                const drawingCards = activePerson.cards.filter(c => !c.isExcluded && (c.typeDrawing || 'Drawing').trim().toLowerCase() === 'drawing');
                const nonDrawingCards = activePerson.cards.filter(c => !c.isExcluded && (c.typeDrawing || 'Drawing').trim().toLowerCase() !== 'drawing');
                const heldCards = activePerson.cards.filter(c => c.isExcluded);
                return (
                  <div className="space-y-5">
                    {drawingCards.length > 0 && (
                      <div className="space-y-2">
                        <div className="text-xs font-bold text-blue-300 flex items-center gap-2">
                          <span className="w-2 h-2 rounded-full bg-blue-400" />
                          <span>Drawing ({drawingCards.length})</span>
                        </div>
                        <div className="overflow-x-auto">
                          <table className="w-full text-left text-xs kpi-work-table">
                            <thead>
                              <tr className="border-b border-slate-700 bg-slate-950/40">
                                <th className="py-2.5 px-3 font-mono font-semibold">Jobcard</th>
                                <th className="py-2.5 px-3 font-semibold">Type</th>
                                <th className="py-2.5 px-3 font-semibold">Proyek</th>
                                <th className="py-2.5 px-3 font-semibold">Deskripsi</th>
                                <th className="py-2.5 px-3 text-center font-semibold">Rev</th>
                                <th className="py-2.5 px-3 text-right font-semibold">Plan JO</th>
                                <th className="py-2.5 px-3 text-right font-semibold">Real JO</th>
                                <th className="py-2.5 px-3 font-semibold">Plan Start</th>
                                <th className="py-2.5 px-3 font-semibold">Plan Finish</th>
                                <th className="py-2.5 px-3 font-semibold">Release</th>
                                <th className="py-2.5 px-3 font-semibold">Status</th>
                                {canEditPerson && <th className="py-2.5 px-3 text-center w-14 font-semibold">Aksi</th>}
                              </tr>
                            </thead>
                            <tbody className="divide-y divide-slate-800">
                              {drawingCards.map(c => {
                                const st = cardStatus(c);
                                const isDescOnly = !!(c as any).noJobcardDesc;
                                return (
                                  <tr key={c.id} className={`hover:bg-slate-900/40 ${isDescOnly ? 'opacity-70' : ''}`}>
                                    <td className="py-2.5 px-3 font-mono font-bold text-amber-300">
                                      {c.kodeJc || <span className={isDescOnly ? 'text-slate-500 font-normal text-[10px]' : 'text-rose-400 font-normal'}>
                                        {isDescOnly ? '(deskripsi)' : '-'}
                                      </span>}
                                    </td>
                                    <td className="py-2.5 px-3">
                                      {!canEditPerson ? (
                                        <span className="text-[10px] px-1.5 py-0.5 rounded font-medium border bg-blue-500/10 text-blue-300 border-blue-500/30">
                                          {c.typeDrawing || 'Drawing'}
                                        </span>
                                      ) : (
                                        <select
                                          value={c.typeDrawing || 'Drawing'}
                                          onChange={(e) => handleChangeCardType(c, e.target.value)}
                                          className="text-[11px] px-2 py-1 rounded font-medium border bg-blue-500/10 text-blue-300 border-blue-500/30 cursor-pointer focus:outline-none"
                                          title="Ubah Type Pekerjaan"
                                        >
                                          {TASK_TYPE_OPTIONS.map(opt => (
                                            <option key={opt} value={opt} className="bg-slate-900 text-slate-200">{opt}</option>
                                          ))}
                                        </select>
                                      )}
                                    </td>
                                    <td className="py-2.5 px-3 font-medium text-emerald-400">{c.project}</td>
                                    <td className="py-2.5 px-3">{c.taskName}</td>
                                    <td className="py-2.5 px-3 text-center font-mono">{isDescOnly ? '-' : c.rev}</td>
                                    <td className="py-2.5 px-3 text-right font-mono text-violet-300">{c.plannedJo || '-'}</td>
                                    <td className="py-2.5 px-3 text-right font-mono text-emerald-400">{c.realJo ? Math.round(c.realJo * 100) / 100 : '-'}</td>
                                    <td className="py-2.5 px-3 font-mono">{formatDisplayDate(c.startDate)}</td>
                                    <td className="py-2.5 px-3 font-mono">{formatDisplayDate(c.endDate)}</td>
                                    <td className="py-2.5 px-3 font-mono">
                                      <span className="text-cyan-300">{formatDisplayDate(c.release)}</span>
                                    </td>
                                    <td className={`py-2.5 px-3 font-semibold ${st.cls}`}>{st.text}</td>
                                    {canEditPerson && (
                                      <td className="py-2.5 px-3 text-center">
                                        <button
                                          onClick={() => handleToggleHoldClick(c)}
                                          className="p-1.5 rounded border transition cursor-pointer bg-amber-500/20 border-amber-500/50 hover:bg-amber-500/30 inline-flex items-center justify-center"
                                          title="Aktif (Klik untuk Hold & isi nilai Score)"
                                        >
                                          <span className="block w-2.5 h-2.5 rounded-full bg-amber-400" />
                                        </button>
                                      </td>
                                    )}
                                  </tr>
                                );
                              })}
                            </tbody>
                          </table>
                        </div>
                      </div>
                    )}

                    {nonDrawingCards.length > 0 && (
                      <div className={`space-y-2 ${drawingCards.length > 0 ? 'pt-3 border-t border-slate-800' : ''}`}>
                        <div className="text-xs font-bold text-purple-300 flex items-center gap-2">
                          <span className="w-2 h-2 rounded-full bg-purple-400" />
                          <span>Non-Drawing ({nonDrawingCards.length})</span>
                        </div>
                        <div className="overflow-x-auto">
                          <table className="w-full text-left text-xs kpi-work-table">
                            <thead>
                              <tr className="border-b border-slate-700 bg-slate-950/40">
                                <th className="py-2.5 px-3 font-mono font-semibold">Jobcard</th>
                                <th className="py-2.5 px-3 font-semibold">Type</th>
                                <th className="py-2.5 px-3 font-semibold">Proyek</th>
                                <th className="py-2.5 px-3 font-semibold">Deskripsi</th>
                                <th className="py-2.5 px-3 text-center font-semibold">Rev</th>
                                <th className="py-2.5 px-3 text-right font-semibold">Plan JO</th>
                                <th className="py-2.5 px-3 text-right font-semibold">Real JO</th>
                                <th className="py-2.5 px-3 font-semibold">Plan Start</th>
                                <th className="py-2.5 px-3 font-semibold">Plan Finish</th>
                                <th className="py-2.5 px-3 font-semibold">Release Finish</th>
                                <th className="py-2.5 px-3 font-semibold">Score</th>
                                <th className="py-2.5 px-3 font-semibold">Status</th>
                                {canEditPerson && <th className="py-2.5 px-3 text-center w-14 font-semibold">Aksi</th>}
                              </tr>
                            </thead>
                            <tbody className="divide-y divide-slate-800">
                              {nonDrawingCards.map(c => {
                                const st = cardStatus(c);
                                const isDescOnly = !!(c as any).noJobcardDesc;
                                return (
                                  <tr key={c.id} className={`hover:bg-slate-900/40 ${isDescOnly ? 'opacity-70' : ''}`}>
                                    <td className="py-2.5 px-3 font-mono font-bold text-amber-300">
                                      {c.kodeJc || <span className={isDescOnly ? 'text-slate-500 font-normal text-[10px]' : 'text-rose-400 font-normal'}>
                                        {isDescOnly ? '(deskripsi)' : '-'}
                                      </span>}
                                    </td>
                                    <td className="py-2.5 px-3">
                                      {!canEditPerson ? (
                                        <span className={`text-[10px] px-1.5 py-0.5 rounded font-medium border ${
                                          c.typeDrawing === 'Evatek' ? 'bg-purple-500/10 text-purple-300 border-purple-500/30' :
                                          c.typeDrawing === 'Tender' ? 'bg-amber-500/10 text-amber-300 border-amber-500/30' :
                                          c.typeDrawing === 'Modeling' ? 'bg-emerald-500/10 text-emerald-300 border-emerald-500/30' :
                                          'bg-blue-500/10 text-blue-300 border-blue-500/30'
                                        }`}>
                                          {c.typeDrawing || 'Drawing'}
                                        </span>
                                      ) : (
                                        <select
                                          value={c.typeDrawing || 'Drawing'}
                                          onChange={(e) => handleChangeCardType(c, e.target.value)}
                                          className={`text-[11px] px-1.5 py-0.5 rounded font-medium border cursor-pointer focus:outline-none ${
                                            c.typeDrawing === 'Evatek' ? 'bg-purple-500/10 text-purple-300 border-purple-500/30' :
                                            c.typeDrawing === 'Tender' ? 'bg-amber-500/10 text-amber-300 border-amber-500/30' :
                                            c.typeDrawing === 'Modeling' ? 'bg-emerald-500/10 text-emerald-300 border-emerald-500/30' :
                                            'bg-slate-800 text-slate-300 border-slate-700'
                                          }`}
                                          title="Ubah Type Pekerjaan"
                                        >
                                          {TASK_TYPE_OPTIONS.map(opt => (
                                            <option key={opt} value={opt} className="bg-slate-900 text-slate-200">{opt}</option>
                                          ))}
                                        </select>
                                      )}
                                    </td>
                                    <td className="py-2.5 px-3 font-medium text-emerald-400">{c.project}</td>
                                    <td className="py-2.5 px-3">{c.taskName}</td>
                                    <td className="py-2.5 px-3 text-center font-mono">{isDescOnly ? '-' : c.rev}</td>
                                    <td className="py-2.5 px-3 text-right font-mono text-violet-300">{c.plannedJo || '-'}</td>
                                    <td className="py-2.5 px-3 text-right font-mono text-emerald-400">{c.realJo ? Math.round(c.realJo * 100) / 100 : '-'}</td>
                                    <td className="py-2.5 px-3 font-mono">{formatDisplayDate(c.startDate)}</td>
                                    <td className="py-2.5 px-3 font-mono">{formatDisplayDate(c.endDate)}</td>
                                    <td className="py-2.5 px-3 font-mono text-[11px]">
                                      {canEditPerson && editingReleaseFinishId === c.id ? (
                                        <div className="flex items-center gap-1">
                                          <input
                                            type="date"
                                            value={editingReleaseFinishVal}
                                            onChange={(e) => setEditingReleaseFinishVal(e.target.value)}
                                            style={{ colorScheme: 'dark' }}
                                            className="px-1.5 py-0.5 bg-slate-900 border border-teal-500 rounded text-xs text-white"
                                            autoFocus
                                          />
                                          <button onClick={() => handleQuickSaveReleaseFinish(c, editingReleaseFinishVal)} className="p-1 text-emerald-400 hover:bg-emerald-500/20 rounded cursor-pointer" title="Simpan Release Finish">
                                            <Check className="w-3 h-3" />
                                          </button>
                                          <button onClick={() => setEditingReleaseFinishId(null)} className="p-1 text-slate-400 hover:text-rose-400 hover:bg-rose-500/20 rounded cursor-pointer" title="Batal">
                                            <X className="w-3 h-3" />
                                          </button>
                                        </div>
                                      ) : (
                                        <div className="flex items-center gap-1.5 group">
                                          <span className="text-teal-300">{formatDisplayDate(c.releaseFinish || '')}</span>
                                          {canEditPerson && (
                                            <button
                                              onClick={() => { setEditingReleaseFinishId(c.id); setEditingReleaseFinishVal(c.releaseFinish || ''); }}
                                              className="p-0.5 rounded text-slate-400 hover:text-teal-300 hover:bg-slate-800 transition cursor-pointer opacity-70 group-hover:opacity-100"
                                              title="Edit Tanggal Release Finish (1 hari = 8 jam Real JO)"
                                            >
                                              <Pencil className="w-3 h-3" />
                                            </button>
                                          )}
                                        </div>
                                      )}
                                    </td>
                                    <td className="py-2 px-2.5 font-mono">
                                      {canEditPerson && editingScoreId === c.id ? (
                                        <div className="flex items-center gap-1">
                                          <input
                                            type="number"
                                            min={1}
                                            max={100}
                                            step="0.1"
                                            value={editingScoreVal}
                                            onChange={(e) => setEditingScoreVal(e.target.value)}
                                            onKeyDown={(e) => {
                                              if (e.key === 'Enter') handleQuickSaveScore(c, editingScoreVal);
                                              if (e.key === 'Escape') { setEditingScoreId(null); setEditingScoreVal(''); }
                                            }}
                                            placeholder="1-100"
                                            className="w-16 px-1.5 py-0.5 bg-slate-900 border border-purple-500 rounded text-xs text-white font-mono"
                                            autoFocus
                                          />
                                          <button onClick={() => handleQuickSaveScore(c, editingScoreVal)} className="p-1 text-emerald-400 hover:bg-emerald-500/20 rounded cursor-pointer" title="Simpan Score">
                                            <Check className="w-3 h-3" />
                                          </button>
                                          <button onClick={() => { setEditingScoreId(null); setEditingScoreVal(''); }} className="p-1 text-slate-400 hover:text-rose-400 hover:bg-rose-500/20 rounded cursor-pointer" title="Batal">
                                            <X className="w-3 h-3" />
                                          </button>
                                        </div>
                                      ) : (
                                        <div className="flex items-center gap-1.5 group">
                                          {typeof c.score === 'number' && !isNaN(c.score) ? (
                                            <span className="px-2 py-0.5 rounded bg-purple-500/15 text-purple-300 border border-purple-500/30 font-bold text-xs">
                                              {Math.round(c.score * 10) / 10}%
                                            </span>
                                          ) : (
                                            <span className="text-slate-500 text-[11px] italic">Belum dinilai</span>
                                          )}
                                          {canEditPerson && (
                                            <button
                                              onClick={() => {
                                                setEditingScoreId(c.id);
                                                setEditingScoreVal(typeof c.score === 'number' && !isNaN(c.score) ? String(c.score) : '');
                                              }}
                                              className="p-0.5 rounded text-slate-400 hover:text-purple-400 hover:bg-slate-800 transition cursor-pointer"
                                              title="Edit Nilai Score (1–100; jika 100 otomatis isi Release Finish hari ini)"
                                            >
                                              <Pencil className="w-3 h-3" />
                                            </button>
                                          )}
                                        </div>
                                      )}
                                    </td>
                                    <td className={`py-2 px-2.5 font-semibold ${typeof c.score === 'number' ? 'text-purple-400' : st.cls}`}>
                                      {typeof c.score === 'number' ? `Dinilai (${Math.round(c.score * 10) / 10}%)` : st.text}
                                    </td>
                                    {canEditPerson && (
                                      <td className="py-2 px-2.5 text-center">
                                        <button
                                          onClick={() => handleToggleHoldClick(c)}
                                          className="p-1.5 rounded border transition cursor-pointer bg-amber-500/20 border-amber-500/50 hover:bg-amber-500/30"
                                          title="Aktif (Klik untuk Hold & isi nilai Score)"
                                        >
                                          <span className="block w-2.5 h-2.5 rounded-full bg-amber-400" />
                                        </button>
                                      </td>
                                    )}
                                  </tr>
                                );
                              })}
                            </tbody>
                          </table>
                        </div>
                      </div>
                    )}

                    {heldCards.length > 0 && (
                      <div className={`space-y-2 ${(drawingCards.length > 0 || nonDrawingCards.length > 0) ? 'pt-3 border-t border-slate-800' : ''}`}>
                        <div className="text-xs font-bold text-rose-400 flex items-center gap-2">
                          <span className="w-2 h-2 rounded-full bg-rose-500" />
                          <span>Hold ({heldCards.length})</span>
                        </div>
                        <div className="overflow-x-auto">
                          <table className="w-full text-left text-xs">
                            <thead>
                              <tr className="text-slate-400 border-b border-slate-800">
                                <th className="py-2 px-2.5 text-amber-400 font-mono">Jobcard</th>
                                <th className="py-2 px-2.5">Type</th>
                                <th className="py-2 px-2.5">Proyek</th>
                                <th className="py-2 px-2.5">Deskripsi &amp; Keterangan Hold</th>
                                <th className="py-2 px-2.5 text-center">Rev</th>
                                <th className="py-2 px-2.5 text-right">Plan JO</th>
                                <th className="py-2 px-2.5 text-right">Real JO</th>
                                <th className="py-2 px-2.5">Plan Start</th>
                                <th className="py-2 px-2.5">Plan Finish</th>
                                <th className="py-2 px-2.5 text-purple-400">Score</th>
                                <th className="py-2 px-2.5">Status</th>
                                {canEditPerson && <th className="py-2 px-2.5 text-center w-14">Aksi</th>}
                              </tr>
                            </thead>
                            <tbody className="divide-y divide-slate-800 text-slate-300">
                              {heldCards.map(c => {
                                const isDescOnly = !!(c as any).noJobcardDesc;
                                return (
                                  <tr key={c.id} className="hover:bg-slate-950/50 bg-rose-950/10">
                                    <td className="py-2 px-2.5 font-mono font-bold text-amber-300">
                                      {c.kodeJc || <span className={isDescOnly ? 'text-slate-500 font-normal text-[10px]' : 'text-rose-400 font-normal'}>
                                        {isDescOnly ? '(deskripsi)' : '-'}
                                      </span>}
                                    </td>
                                    <td className="py-2 px-2.5">
                                      {!canEditPerson ? (
                                        <span className={`text-[10px] px-1.5 py-0.5 rounded font-medium border ${
                                          c.typeDrawing === 'Evatek' ? 'bg-purple-500/10 text-purple-300 border-purple-500/30' :
                                          c.typeDrawing === 'Tender' ? 'bg-amber-500/10 text-amber-300 border-amber-500/30' :
                                          c.typeDrawing === 'Modeling' ? 'bg-emerald-500/10 text-emerald-300 border-emerald-500/30' :
                                          'bg-blue-500/10 text-blue-300 border-blue-500/30'
                                        }`}>
                                          {c.typeDrawing || 'Drawing'}
                                        </span>
                                      ) : (
                                        <select
                                          value={c.typeDrawing || 'Drawing'}
                                          onChange={(e) => handleChangeCardType(c, e.target.value)}
                                          className={`text-[11px] px-1.5 py-0.5 rounded font-medium border cursor-pointer focus:outline-none ${
                                            c.typeDrawing === 'Evatek' ? 'bg-purple-500/10 text-purple-300 border-purple-500/30' :
                                            c.typeDrawing === 'Tender' ? 'bg-amber-500/10 text-amber-300 border-amber-500/30' :
                                            c.typeDrawing === 'Modeling' ? 'bg-emerald-500/10 text-emerald-300 border-emerald-500/30' :
                                            'bg-blue-500/10 text-blue-300 border-blue-500/30'
                                          }`}
                                          title="Ubah Type Pekerjaan"
                                        >
                                          {TASK_TYPE_OPTIONS.map(opt => (
                                            <option key={opt} value={opt} className="bg-slate-900 text-slate-200">{opt}</option>
                                          ))}
                                        </select>
                                      )}
                                    </td>
                                    <td className="py-2 px-2.5 text-emerald-400">{c.project}</td>
                                    <td className="py-2 px-2.5 text-slate-200">
                                      <div>{c.taskName}</div>
                                      {c.excludeComment && (
                                        <div className="mt-1 inline-flex items-center gap-1 px-1.5 py-0.5 rounded bg-rose-500/15 border border-rose-500/30 text-[10px] text-rose-300">
                                          {c.excludeComment}
                                        </div>
                                      )}
                                    </td>
                                    <td className="py-2 px-2.5 text-center font-mono">{isDescOnly ? '-' : c.rev}</td>
                                    <td className="py-2 px-2.5 text-right font-mono text-violet-300">{c.plannedJo || '-'}</td>
                                    <td className="py-2 px-2.5 text-right font-mono text-emerald-400">{c.realJo ? Math.round(c.realJo * 100) / 100 : '-'}</td>
                                    <td className="py-2 px-2.5 font-mono">{formatDisplayDate(c.startDate)}</td>
                                    <td className="py-2 px-2.5 font-mono">{formatDisplayDate(c.endDate)}</td>
                                    <td className="py-2 px-2.5 font-mono">
                                      {typeof c.holdScore === 'number' && !isNaN(c.holdScore) ? (
                                        <span className="px-2 py-0.5 rounded bg-purple-500/15 text-purple-300 border border-purple-500/30 font-bold text-xs">
                                          {Math.round(c.holdScore * 10) / 10}%
                                        </span>
                                      ) : (
                                        <span className="text-slate-500">-</span>
                                      )}
                                    </td>
                                    <td className="py-2 px-2.5 font-semibold text-rose-400">HOLD</td>
                                    {canEditPerson && (
                                      <td className="py-2 px-2.5 text-center">
                                        <button
                                          onClick={() => handleToggleHoldClick(c)}
                                          className="p-1.5 rounded border transition cursor-pointer bg-rose-500/20 border-rose-500/50 hover:bg-rose-500/30"
                                          title={`HOLD${typeof c.holdScore === 'number' ? ` (Score: ${Math.round(c.holdScore * 10) / 10}%)` : ''}${c.excludeComment ? ` · ${c.excludeComment}` : ''} — Klik untuk lepas Hold`}
                                        >
                                          <span className="block w-2.5 h-2.5 rounded-full bg-rose-500" />
                                        </button>
                                      </td>
                                    )}
                                  </tr>
                                );
                              })}
                            </tbody>
                          </table>
                        </div>
                      </div>
                    )}
                  </div>
                );
              })()}
            </div>
          </div>
        )}
      </main>

      {/* Modal Detail Saat Nilai Accomplishment (%) Dikelik */}
      {timesheetDetailModal && (
        <div
          className="fixed inset-0 z-50 bg-black/75 backdrop-blur-sm flex items-center justify-center p-4"
          onClick={() => setTimesheetDetailModal(null)}
        >
          <div
            className="bg-slate-900 border border-slate-700 rounded-2xl max-w-sm w-full p-5 space-y-4 shadow-2xl"
            onClick={e => e.stopPropagation()}
          >
            <div className="flex items-start justify-between gap-3">
              <div>
                <div className="flex items-center gap-2">
                  <span
                    className={`px-2.5 py-0.5 text-xs font-bold uppercase rounded border ${
                      timesheetDetailModal.kind === 'overtime'
                        ? 'bg-purple-500/15 text-purple-300 border-purple-500/30'
                        : 'bg-sky-500/15 text-sky-300 border-sky-500/30'
                    }`}
                  >
                    {timesheetDetailModal.kind === 'overtime' ? 'Overtime' : 'Tidak Overtime (Reguler)'}
                  </span>
                  <span className="text-xs font-semibold text-blue-400">Bulan {timesheetDetailModal.month}</span>
                </div>
                <h3 className="text-sm font-bold text-white mt-1.5">{timesheetDetailModal.personName}</h3>
              </div>
              <button
                onClick={() => setTimesheetDetailModal(null)}
                className="p-1 text-slate-400 hover:text-white rounded-lg hover:bg-slate-800 cursor-pointer"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="bg-slate-950 border border-slate-800 rounded-xl p-4 space-y-2.5">
              <div className="flex items-center justify-between border-b border-slate-800 pb-2">
                <span className="text-xs text-slate-400">Accomplishment (%)</span>
                <span className="text-base font-bold font-mono text-emerald-400">
                  {Math.round(timesheetDetailModal.accomplishment * 10) / 10}%
                </span>
              </div>

              {timesheetDetailModal.kind === 'overtime' ? (
                <>
                  <div className="flex items-center justify-between text-xs">
                    <span className="text-slate-300">Total Overtime Hours</span>
                    <span className="font-bold font-mono text-white">
                      {(Math.round((timesheetDetailModal.otHours ?? 0) * 100) / 100).toLocaleString('id-ID')} jam
                    </span>
                  </div>
                  <div className="flex items-center justify-between text-xs">
                    <span className="text-slate-300">Total Timesheet Hours</span>
                    <span className="font-bold font-mono text-purple-300">
                      {(Math.round((timesheetDetailModal.tsHours ?? 0) * 100) / 100).toLocaleString('id-ID')} jam
                    </span>
                  </div>
                </>
              ) : (
                <>
                  <div className="flex items-center justify-between text-xs">
                    <span className="text-slate-300">Expected Total of Timesheet</span>
                    <span className="font-bold font-mono text-white">
                      {(Math.round((timesheetDetailModal.expectedTs ?? 0) * 100) / 100).toLocaleString('id-ID')} hari
                    </span>
                  </div>
                  <div className="flex items-center justify-between text-xs">
                    <span className="text-slate-300">Total of Timesheet</span>
                    <span className="font-bold font-mono text-sky-300">
                      {(Math.round((timesheetDetailModal.totalTs ?? 0) * 100) / 100).toLocaleString('id-ID')} hari
                    </span>
                  </div>
                </>
              )}
            </div>

            <div className="flex justify-end">
              <button
                onClick={() => setTimesheetDetailModal(null)}
                className="px-4 py-1.5 bg-slate-800 hover:bg-slate-700 text-white text-xs font-semibold rounded-lg cursor-pointer"
              >
                Tutup
              </button>
            </div>
          </div>
        </div>
      )}
      {/* Modal Detail Efisiensi JO Tiap Jobcard (Drawing / Non Drawing) */}
      {efisiensiDetailModal && (
        <div
          className="fixed inset-0 z-50 bg-black/75 backdrop-blur-sm flex items-center justify-center p-4"
          onClick={() => setEfisiensiDetailModal(null)}
        >
          <div
            className="bg-slate-900 border border-slate-700 rounded-2xl w-full max-w-4xl max-h-[85vh] flex flex-col shadow-2xl overflow-hidden"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="px-5 py-3.5 border-b border-slate-800 flex items-center justify-between bg-slate-950/60">
              <div>
                <h3 className="text-sm font-bold text-white">
                  Detail Nilai Efisiensi JO — {efisiensiDetailModal.kind === 'drawing' ? 'Drawing' : 'Non Drawing'}
                </h3>
                <p className="text-[11px] text-slate-400">
                  {efisiensiDetailModal.personName} · {efisiensiDetailModal.items.length} Jobcard
                </p>
              </div>
              <button onClick={() => setEfisiensiDetailModal(null)} className="text-slate-400 hover:text-white cursor-pointer">
                <X className="w-4 h-4" />
              </button>
            </div>
            <div className="p-4 overflow-auto flex-1">
              {efisiensiDetailModal.items.length === 0 ? (
                <div className="py-8 text-center text-xs text-slate-500 italic">
                  Tidak ada jobcard {efisiensiDetailModal.kind === 'drawing' ? 'Drawing' : 'Non Drawing'}.
                </div>
              ) : (
                <table className="w-full text-left text-xs">
                  <thead>
                    <tr className="text-slate-400 border-b border-slate-800">
                      <th className="py-2 px-2.5 font-mono text-amber-400">Jobcard</th>
                      <th className="py-2 px-2.5">Type</th>
                      <th className="py-2 px-2.5">Proyek</th>
                      <th className="py-2 px-2.5">Deskripsi</th>
                      <th className="py-2 px-2.5">Bulan</th>
                      <th className="py-2 px-2.5 text-right">Plan JO</th>
                      <th className="py-2 px-2.5 text-right">Real JO</th>
                      <th className="py-2 px-2.5 text-right">x (Plan-Real)</th>
                      <th className="py-2 px-2.5 text-right">Nilai y / Hold</th>
                      <th className="py-2 px-2.5 text-right">TS</th>
                      <th className="py-2 px-2.5 text-right text-emerald-400">Hasil</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-800 text-slate-300">
                    {efisiensiDetailModal.items.map(item => {
                      const diffX = item.plannedJo - item.realJo;
                      return (
                        <tr key={item.id} className="hover:bg-slate-950/50">
                          <td className="py-2 px-2.5 font-mono font-bold text-amber-300">{item.kodeJc || '-'}</td>
                          <td className="py-2 px-2.5 text-[11px]">{item.type}</td>
                          <td className="py-2 px-2.5 text-emerald-400 font-mono">{item.project}</td>
                          <td className="py-2 px-2.5 text-slate-200 max-w-[220px] truncate" title={item.taskName}>{item.taskName}</td>
                          <td className="py-2 px-2.5 text-slate-400">{item.month}</td>
                          <td className="py-2 px-2.5 text-right font-mono text-violet-300">{item.plannedJo || '-'}</td>
                          <td className="py-2 px-2.5 text-right font-mono text-emerald-400">{item.realJo ? Math.round(item.realJo * 100) / 100 : 0}</td>
                          <td className="py-2 px-2.5 text-right font-mono">
                            {item.isHeld ? <span className="text-rose-400 text-[10px] font-bold">HOLD</span> : (item.plannedJo > 0 ? Math.round(diffX * 100) / 100 : '-')}
                          </td>
                          <td className="py-2 px-2.5 text-right font-mono text-cyan-300">
                            {item.baseScore !== null ? `${Math.round(item.baseScore * 10) / 10}%` : <span className="text-rose-400">Error</span>}
                          </td>
                          <td className="py-2 px-2.5 text-right font-mono text-indigo-300">
                            {item.tsScore !== null ? `${Math.round(item.tsScore * 10) / 10}%` : '-'}
                          </td>
                          <td className="py-2 px-2.5 text-right font-mono font-bold text-emerald-400">
                            {item.finalScore !== null ? `${Math.round(item.finalScore * 10) / 10}%` : <span className="text-rose-400 font-normal">Error</span>}
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              )}
            </div>
            <div className="px-5 py-3 border-t border-slate-800 bg-slate-950/60 flex justify-end">
              <button
                onClick={() => setEfisiensiDetailModal(null)}
                className="px-4 py-1.5 bg-slate-800 hover:bg-slate-700 text-white text-xs font-semibold rounded-lg cursor-pointer"
              >
                Tutup
              </button>
            </div>
          </div>
        </div>
      )}

<<<<<<< HEAD
=======
      {/* Modal Detail Release Drawing Tiap Jobcard (Drawing / Non Drawing) */}
      {releaseDetailModal && (() => {
        const releasedCount = releaseDetailModal.items.filter(i => i.isReleased).length;
        const totalCount = releaseDetailModal.items.length;
        const pct = totalCount > 0 ? Math.round((releasedCount / totalCount) * 1000) / 10 : null;
        return (
          <div
            className="fixed inset-0 z-50 bg-black/75 backdrop-blur-sm flex items-center justify-center p-4"
            onClick={() => setReleaseDetailModal(null)}
          >
            <div
              className="bg-slate-900 border border-slate-700 rounded-2xl w-full max-w-4xl max-h-[85vh] flex flex-col shadow-2xl overflow-hidden"
              onClick={(e) => e.stopPropagation()}
            >
              <div className="px-5 py-3.5 border-b border-slate-800 flex items-center justify-between bg-slate-950/60">
                <div>
                  <h3 className="text-sm font-bold text-white">
                    Detail Release Drawing — {releaseDetailModal.kind === 'drawing' ? 'Drawing' : 'Non Drawing'}
                  </h3>
                  <p className="text-[11px] text-slate-400">
                    {releaseDetailModal.personName} · {releasedCount}/{totalCount} Release{pct !== null ? ` (${pct}%)` : ''}
                  </p>
                </div>
                <button onClick={() => setReleaseDetailModal(null)} className="text-slate-400 hover:text-white cursor-pointer">
                  <X className="w-4 h-4" />
                </button>
              </div>
              <div className="p-4 overflow-auto flex-1">
                {releaseDetailModal.items.length === 0 ? (
                  <div className="py-8 text-center text-xs text-slate-500 italic">
                    Tidak ada jobcard {releaseDetailModal.kind === 'drawing' ? 'Drawing' : 'Non Drawing'}.
                  </div>
                ) : (
                  <table className="w-full text-left text-xs">
                    <thead>
                      <tr className="text-slate-400 border-b border-slate-800">
                        <th className="py-2 px-2.5 font-mono text-amber-400">Jobcard</th>
                        <th className="py-2 px-2.5">Type</th>
                        <th className="py-2 px-2.5">Proyek</th>
                        <th className="py-2 px-2.5">Deskripsi</th>
                        <th className="py-2 px-2.5">Bulan</th>
                        <th className="py-2 px-2.5">Plan Finish</th>
                        {releaseDetailModal.kind === 'drawing' ? (
                          <th className="py-2 px-2.5 text-center">Rev</th>
                        ) : (
                          <th className="py-2 px-2.5 text-right">Score</th>
                        )}
                        <th className="py-2 px-2.5">
                          {releaseDetailModal.kind === 'drawing' ? 'Release Date' : 'Release Finish'}
                        </th>
                        <th className="py-2 px-2.5 text-center">Status</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-800 text-slate-300">
                      {releaseDetailModal.items.map(item => (
                        <tr key={item.id} className="hover:bg-slate-950/50">
                          <td className="py-2 px-2.5 font-mono font-bold text-amber-300">{item.kodeJc || '-'}</td>
                          <td className="py-2 px-2.5 text-[11px]">{item.type}</td>
                          <td className="py-2 px-2.5 text-emerald-400 font-mono">{item.project}</td>
                          <td className="py-2 px-2.5 text-slate-200 max-w-[220px] truncate" title={item.taskName}>{item.taskName}</td>
                          <td className="py-2 px-2.5 text-slate-400">{item.month}</td>
                          <td className="py-2 px-2.5 font-mono text-slate-400">{item.endDate || '-'}</td>
                          {releaseDetailModal.kind === 'drawing' ? (
                            <td className="py-2 px-2.5 text-center font-mono text-slate-300">{item.rev !== '' ? item.rev : '-'}</td>
                          ) : (
                            <td className="py-2 px-2.5 text-right font-mono text-cyan-300">
                              {item.score !== null ? `${item.score}%` : '-'}
                            </td>
                          )}
                          <td className="py-2 px-2.5 font-mono text-slate-300">{item.releaseDate || '-'}</td>
                          <td className="py-2 px-2.5 text-center">
                            {item.isReleased ? (
                              <span className="inline-flex items-center px-2 py-0.5 rounded-full text-[10px] font-bold bg-emerald-500/15 text-emerald-400 border border-emerald-500/30">
                                Release
                              </span>
                            ) : (
                              <span className="inline-flex items-center px-2 py-0.5 rounded-full text-[10px] font-bold bg-rose-500/15 text-rose-400 border border-rose-500/30">
                                Belum Release
                              </span>
                            )}
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                )}
              </div>
              <div className="px-5 py-3 border-t border-slate-800 bg-slate-950/60 flex justify-end">
                <button
                  onClick={() => setReleaseDetailModal(null)}
                  className="px-4 py-1.5 bg-slate-800 hover:bg-slate-700 text-white text-xs font-semibold rounded-lg cursor-pointer"
                >
                  Tutup
                </button>
              </div>
            </div>
          </div>
        );
      })()}

>>>>>>> main
      {/* Modal Hold Jobcard & Isi Score */}
      {holdingCard && (
        <div className="fixed inset-0 z-50 bg-black/75 flex items-center justify-center p-4 backdrop-blur-sm">
          <div className="bg-slate-900 border border-rose-500/40 rounded-2xl w-full max-w-md shadow-2xl overflow-hidden">
            <div className="px-5 py-3.5 border-b border-slate-800 flex items-center justify-between bg-slate-950/60">
              <div className="flex items-center gap-2">
                <span className="w-2.5 h-2.5 rounded-full bg-rose-500" />
                <h3 className="text-sm font-bold text-white">Hold Jobcard &amp; Isi Nilai Score</h3>
              </div>
              <button onClick={() => setHoldingCard(null)} className="text-slate-400 hover:text-white cursor-pointer">
                <X className="w-4 h-4" />
              </button>
            </div>
            <form onSubmit={handleConfirmHold} className="p-5 space-y-3.5 text-xs">
              <div className="bg-slate-950 border border-slate-800 rounded-lg p-3 space-y-1">
                <div className="text-[11px] font-mono text-amber-300 font-bold">{holdingCard.kodeJc || '(Tanpa Kode Jobcard)'} · {holdingCard.project}</div>
                <div className="text-slate-300">{holdingCard.taskName}</div>
              </div>
              <div>
                <label className="block text-slate-300 font-semibold mb-1.5">Nilai Score / Progress (%) <span className="text-rose-400">*</span></label>
                <input
                  type="number"
                  min={1}
                  max={99}
                  step="0.1"
                  value={holdScoreInput}
                  onChange={(e) => setHoldScoreInput(e.target.value)}
                  placeholder="1 - 99 (contoh: 80)"
                  required
                  autoFocus
                  className="w-full px-3 py-2 bg-slate-950 border border-slate-700 rounded-lg text-white font-mono focus:outline-none focus:border-rose-500"
                />
                <p className="text-[11px] text-slate-400 mt-1">Efisiensi JO untuk item Hold = Progress (Score) × Nilai TS.</p>
              </div>
              <div>
                <label className="block text-slate-300 font-semibold mb-1.5">Alasan / Comment (opsional)</label>
                <textarea
                  rows={2}
                  value={holdCommentInput}
                  onChange={(e) => setHoldCommentInput(e.target.value)}
                  placeholder="Contoh: Menunggu revisi klien, hold sementara, dll."
                  className="w-full px-3 py-2 bg-slate-950 border border-slate-700 rounded-lg text-white focus:outline-none focus:border-rose-500 resize-none"
                />
              </div>
              <div className="pt-2 border-t border-slate-800 flex justify-end gap-2">
                <button
                  type="button"
                  onClick={() => setHoldingCard(null)}
                  className="px-4 py-2 bg-slate-800 hover:bg-slate-700 text-slate-300 font-semibold rounded-lg cursor-pointer transition"
                >
                  Batal
                </button>
                <button
                  type="submit"
                  className="px-4 py-2 bg-rose-600 hover:bg-rose-500 text-white font-bold rounded-lg cursor-pointer transition"
                >
                  Simpan Hold &amp; Score
                </button>
              </div>
            </form>
          </div>
        </div>
      )}
    </div>
  );
}