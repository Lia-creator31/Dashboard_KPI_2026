import React, { useState, useEffect, useCallback, useMemo, useRef, ChangeEvent } from 'react';
import { departmentsData, Department } from '../data';
import * as XLSX from 'xlsx';
import { supabase } from '../lib/supabase';
import { UserSession } from '../App';
import { resolveDrawingProject, GOOGLE_DRIVE_SHEETS, findMatchingDriveSheet, ALL_DRIVE_PROJECT_KEYS, isCorpProject, splitTaskToDrawingParts, combineDrawingParts, getFormDriveProjectOptions, fetchDrawingControlRowsForProject, DrawingControlRow, findDrawingPlanInfo, calculatePlanFinish, calculateRealJoFromReleaseFinish, TASK_TYPE_OPTIONS, findCorpDrawingRelease } from '../lib/projectCandidates';
import { syncRealisasiToJobCards, sameNameFuzzy } from '../lib/realisasiSync';
const KpiDashboardPage = React.lazy(() => import('./KpiDashboardPage')); 
import { DeptWeeklyTimeOffPanel, CutiSakitPanel, fetchSisaCuti, SisaCutiData, getKadepForDept, isPimpinanDivDept } from './RendalPage';
import {
  Building2, Briefcase, HardHat, ArrowLeft, ChevronRight, ChevronDown, ChevronUp,
  Pencil, Trash2, X, Check, Printer, FileCheck, Clock, Sparkles, Search, TrendingUp,
  Users, FileSpreadsheet, Lock, RefreshCw
} from 'lucide-react';

const excelGlobUrls = import.meta.glob('./*.xlsx', {
  query: '?url',
  import: 'default',
  eager: true
}) as Record<string, string>;

const parentExcelGlobUrls = import.meta.glob('../*.xlsx', {
  query: '?url',
  import: 'default',
  eager: true
}) as Record<string, string>;

const timeOffUrl = excelGlobUrls['./TIME_OFF_DIVISI_DESAIN.xlsx'] || parentExcelGlobUrls['../TIME_OFF_DIVISI_DESAIN.xlsx'];

const GAS_DRAWING_API_URL = 'https://script.google.com/macros/s/AKfycbx7bLS2vj_oeW4xDFp3a98A19pN347TuQHRceeFVxZZVC84E398vb4rqEK2SQ0JxMpD/exec';

export interface ParsedMember {
  nama: string;
  nip: string;
  status: string;
  jabatan: string;
  biro: string;
  dept: string;
}

interface TaskItem {
  id: string;
  biroName: string;
  project: string;
  taskName: string;
  startDate: string;
  endDate: string;
  pic: string;
  jo: string;
  kodeJc: string;
  rev?: string;
  realJo?: string;
  release?: string;
  releaseFinish?: string;
  type?: string;
  score?: number | null;
  isExcluded?: boolean;
  excludeComment?: string;
  holdScore?: number | null;
}

interface SelectOption {
  value: string;
  label: string;
}

interface SelectedFormPage {
  biroName: string;
  deptName: string;
}

interface KabiroPageProps {
  user: UserSession;
  onLogout: () => void;
}

function SearchableSelect({
  options,
  value,
  onChange,
  placeholder = 'Ketik untuk mencari...',
  required = false,
  allowCustom = false,
  onAddCustom,
  customAddLabel = '+ Tambah',
}: {
  options: (string | SelectOption)[];
  value: string;
  onChange: (val: string) => void;
  placeholder?: string;
  required?: boolean;
  allowCustom?: boolean;
  onAddCustom?: (val: string) => void;
  customAddLabel?: string;
}) {
  const [isOpen, setIsOpen] = useState(false);
  const [search, setSearch] = useState('');
  const wrapperRef = useRef<HTMLDivElement>(null);

  const normalizedOptions = useMemo<SelectOption[]>(() => {
    if (!options) return [];
    return options.map(opt => typeof opt === 'string' ? { value: opt, label: opt } : opt);
  }, [options]);

  const selectedOption = useMemo(() => {
    return normalizedOptions.find(opt => opt.value === value);
  }, [normalizedOptions, value]);

  useEffect(() => {
    if (!isOpen) {
      setSearch(selectedOption ? selectedOption.label : (value || ''));
    }
  }, [selectedOption, value, isOpen]);

  const filtered = useMemo(() => {
    if (!search || !isOpen) return normalizedOptions;
    const s = search.toLowerCase();
    return normalizedOptions.filter(opt =>
      opt.label.toLowerCase().includes(s) || opt.value.toLowerCase().includes(s)
    );
  }, [normalizedOptions, search, isOpen]);

  const trimmedSearch = search.trim();
  const hasExactMatch = useMemo(() => {
    if (!trimmedSearch) return true;
    const low = trimmedSearch.toLowerCase();
    return normalizedOptions.some(opt => opt.value.toLowerCase() === low || opt.label.toLowerCase() === low);
  }, [normalizedOptions, trimmedSearch]);

  useEffect(() => {
    function handleClickOutside(event: MouseEvent) {
      if (wrapperRef.current && !wrapperRef.current.contains(event.target as Node)) {
        if (isOpen && allowCustom && trimmedSearch && filtered.length === 0) {
          if (onAddCustom) onAddCustom(trimmedSearch);
          onChange(trimmedSearch);
          setSearch(trimmedSearch);
        } else {
          setSearch(selectedOption ? selectedOption.label : (value || ''));
        }
        setIsOpen(false);
      }
    }
    document.addEventListener('mousedown', handleClickOutside);
    return () => document.removeEventListener('mousedown', handleClickOutside);
  }, [selectedOption, value, isOpen, allowCustom, trimmedSearch, filtered.length, onAddCustom, onChange]);

  return (
    <div ref={wrapperRef} className="relative w-full">
      <div className="relative">
        <input
          type="text"
          value={isOpen ? search : (selectedOption ? selectedOption.label : (value || ''))}
          onChange={(e) => {
            setSearch(e.target.value);
            if (!isOpen) setIsOpen(true);
          }}
          onFocus={() => {
            setIsOpen(true);
            setSearch('');
          }}
          onKeyDown={(e) => {
            if (e.key === 'Enter' && isOpen) {
              e.preventDefault();
              if (allowCustom && trimmedSearch && !hasExactMatch) {
                if (onAddCustom) onAddCustom(trimmedSearch);
                onChange(trimmedSearch);
                setSearch(trimmedSearch);
                setIsOpen(false);
              }
            }
          }}
          placeholder={placeholder}
          required={required && !value}
          className="w-full px-3 py-2 bg-slate-950 border border-slate-700 rounded-lg text-white focus:outline-none focus:border-blue-500 pr-8 text-xs cursor-text"
        />
        <div className="absolute right-2.5 top-1/2 -translate-y-1/2 text-slate-400 pointer-events-none">
          <ChevronDown className={`w-3.5 h-3.5 transition-transform duration-200 ${isOpen ? 'rotate-180 text-blue-400' : ''}`} />
        </div>
      </div>

      {isOpen && (
        <div className="absolute left-0 right-0 top-full mt-1 z-50 bg-slate-900 border border-slate-700 rounded-lg shadow-2xl max-h-56 overflow-y-auto divide-y divide-slate-800 animate-fadeIn text-xs">
          {filtered.length > 0 ? (
            <>
              {filtered.map((opt, i) => (
                <div
                  key={i}
                  onClick={() => {
                    onChange(opt.value);
                    setSearch(opt.label);
                    setIsOpen(false);
                  }}
                  className={`px-3 py-2 cursor-pointer hover:bg-blue-600 hover:text-white transition flex items-center justify-between ${opt.value === value ? 'bg-slate-800 text-blue-400 font-semibold' : 'text-slate-200'}`}
                >
                  <span className="truncate">{opt.label}</span>
                  {opt.value === value && <Check className="w-3.5 h-3.5 shrink-0 ml-2 text-blue-400" />}
                </div>
              ))}
              {allowCustom && trimmedSearch && !hasExactMatch && (
                <div className="px-3 py-2.5 bg-slate-950/80 flex items-center justify-between gap-2">
                  <span className="text-slate-400 italic truncate">Tambah "{trimmedSearch}"</span>
                  <button
                    type="button"
                    onMouseDown={(e) => e.preventDefault()}
                    onClick={(e) => {
                      e.preventDefault();
                      e.stopPropagation();
                      if (onAddCustom) onAddCustom(trimmedSearch);
                      onChange(trimmedSearch);
                      setSearch(trimmedSearch);
                      setIsOpen(false);
                    }}
                    className="px-2.5 py-1 bg-emerald-600 hover:bg-emerald-500 text-white font-semibold rounded-md text-[11px] shrink-0 cursor-pointer transition"
                  >
                    {customAddLabel}
                  </button>
                </div>
              )}
            </>
          ) : (
            <div className="px-3 py-2.5 flex items-center justify-between gap-2">
              <span className="text-slate-400 italic truncate">
                Tidak ditemukan "{search}"
              </span>
              {allowCustom && trimmedSearch && (
                <button
                  type="button"
                  onMouseDown={(e) => e.preventDefault()}
                  onClick={(e) => {
                    e.preventDefault();
                    e.stopPropagation();
                    if (onAddCustom) onAddCustom(trimmedSearch);
                    onChange(trimmedSearch);
                    setSearch(trimmedSearch);
                    setIsOpen(false);
                  }}
                  className="px-2.5 py-1 bg-emerald-600 hover:bg-emerald-500 text-white font-semibold rounded-md text-[11px] shrink-0 cursor-pointer transition"
                >
                  {customAddLabel}
                </button>
              )}
            </div>
          )}
        </div>
      )}
    </div>
  );
}

function cleanText(str: string): string {
  return (str || '').toLowerCase().replace(/[^a-z0-9]/g, '').trim();
}

const indoMonthsMap: Record<string, string> = {
  jan: '01', januari: '01', january: '01',
  feb: '02', februari: '02', february: '02',
  mar: '03', maret: '03', march: '03',
  apr: '04', april: '04',
  mei: '05', may: '05',
  jun: '06', juni: '06', june: '06',
  jul: '07', juli: '07', july: '07',
  agu: '08', ags: '08', agustus: '08', aug: '08', august: '08',
  sep: '09', september: '09',
  okt: '10', oktober: '10', oct: '10', october: '10',
  nov: '11', november: '11',
  des: '12', desember: '12', dec: '12', december: '12'
};

function parseToStandardDate(val: any): string {
  if (!val) return '';
  let str = String(val).trim();
  if (!str || str === '-' || str.toLowerCase() === 'nan') return '';
  str = str.replace(/^(senin|selasa|rabu|kamis|jumat|sabtu|minggu|mon|tue|wed|thu|fri|sat|sun)[a-z]*,?\s*/i, '').trim();
  if (str.toLowerCase().includes('t') && str.length >= 10 && /^\d{4}-\d{2}-\d{2}/.test(str)) return str.slice(0, 10);
  if (/^\d{4}-\d{2}-\d{2}$/.test(str)) return str;
  const mJs = str.match(/^([A-Za-z]+)\s+(\d{1,2}),?\s+(\d{4})/);
  if (mJs) {
    const mon = indoMonthsMap[mJs[1].toLowerCase()] || indoMonthsMap[mJs[1].toLowerCase().slice(0, 3)] || '01';
    return `${mJs[3]}-${mon}-${mJs[2].padStart(2, '0')}`;
  }
  const mDdMon = str.match(/^(\d{1,2})[-/\s]+([A-Za-z]+)[-/\s]+(\d{2,4})/);
  if (mDdMon) {
    let y = mDdMon[3]; if (y.length === 2) y = '20' + y;
    const mon = indoMonthsMap[mDdMon[2].toLowerCase()] || indoMonthsMap[mDdMon[2].toLowerCase().slice(0, 3)] || '01';
    return `${y}-${mon}-${mDdMon[1].padStart(2, '0')}`;
  }
  const mYMon = str.match(/^(\d{4})[-/\s]+([A-Za-z]+)[-/\s]+(\d{1,2})/);
  if (mYMon) {
    const mon = indoMonthsMap[mYMon[2].toLowerCase()] || indoMonthsMap[mYMon[2].toLowerCase().slice(0, 3)] || '01';
    return `${mYMon[1]}-${mon}-${mYMon[3].padStart(2, '0')}`;
  }
  const mDmy = str.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})$/);
  if (mDmy) return `${mDmy[3]}-${mDmy[2].padStart(2, '0')}-${mDmy[1].padStart(2, '0')}`;
  const mYmd = str.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$/);
  if (mYmd) return `${mYmd[1]}-${mYmd[2].padStart(2, '0')}-${mYmd[3].padStart(2, '0')}`;
  const num = Number(str);
  if (!isNaN(num) && num > 30000 && num < 60000) {
    const d = new Date(Math.round((num - 25569) * 86400 * 1000));
    return d.toISOString().split('T')[0];
  }
  return str;
}

function formatDisplayDate(val: any): string {
  if (!val) return '-';
  const iso = parseToStandardDate(val);
  const m = iso.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (m) return `${m[3]}-${m[2]}-${m[1]}`;
  const clean = String(val).replace(/^(senin|selasa|rabu|kamis|jumat|sabtu|minggu|mon|tue|wed|thu|fri|sat|sun)[a-z]*,?\s*/i, '').trim();
  return clean || '-';
}

function getLocalRev(id: string, defaultVal: string = '0'): string {
  try {
    const map = JSON.parse(localStorage.getItem('task_rev_map') || '{}');
    return map[id] !== undefined ? String(map[id]) : defaultVal;
  } catch { return defaultVal; }
}

function getLocalRelease(id: string, defaultVal: string = ''): string {
  try {
    const map = JSON.parse(localStorage.getItem('task_release_map') || '{}');
    return map[id] !== undefined ? String(map[id]) : defaultVal;
  } catch { return defaultVal; }
}

function saveLocalRelease(id: string, val: string) {
  try {
    const map = JSON.parse(localStorage.getItem('task_release_map') || '{}');
    map[id] = val;
    localStorage.setItem('task_release_map', JSON.stringify(map));
  } catch {}
}

function getLocalType(id: string, defaultVal: string = 'Drawing'): string {
  try {
    const map = JSON.parse(localStorage.getItem('task_type_map') || '{}');
    return map[id] !== undefined ? String(map[id]) : defaultVal;
  } catch { return defaultVal; }
}

function saveLocalType(id: string, val: string) {
  try {
    const map = JSON.parse(localStorage.getItem('task_type_map') || '{}');
    map[id] = val;
    localStorage.setItem('task_type_map', JSON.stringify(map));
  } catch {}
}

function getLocalReleaseFinish(id: string, defaultVal: string = ''): string {
  try {
    const map = JSON.parse(localStorage.getItem('task_release_finish_map') || '{}');
    return map[id] !== undefined ? String(map[id]) : defaultVal;
  } catch { return defaultVal; }
}

function saveLocalReleaseFinish(id: string, val: string) {
  try {
    const map = JSON.parse(localStorage.getItem('task_release_finish_map') || '{}');
    map[id] = val;
    localStorage.setItem('task_release_finish_map', JSON.stringify(map));
  } catch {}
}

function getLocalExclude(id: string): { excluded: boolean; comment: string; holdScore: number | null } {
  try {
    const map = JSON.parse(localStorage.getItem('task_excluded_map') || '{}');
    const entry = map[id];
    if (entry && typeof entry === 'object') {
      const hs = entry.holdScore !== undefined && entry.holdScore !== null && !isNaN(Number(entry.holdScore))
        ? Number(entry.holdScore)
        : null;
      return { excluded: !!entry.excluded, comment: String(entry.comment || ''), holdScore: hs };
    }
    return { excluded: false, comment: '', holdScore: null };
  } catch { return { excluded: false, comment: '', holdScore: null }; }
}

function saveLocalExclude(id: string, excluded: boolean, comment: string, holdScore: number | null) {
  try {
    const map = JSON.parse(localStorage.getItem('task_excluded_map') || '{}');
    if (excluded) {
      map[id] = { excluded: true, comment, holdScore };
    } else {
      delete map[id];
    }
    localStorage.setItem('task_excluded_map', JSON.stringify(map));
  } catch {}
}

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

function getBiroPrefix(biroName: string): string {
  const b = (biroName || '').toLowerCase().replace('&', ' dan ').trim();
  if (b.includes('dokumen') || (b.includes('perencanaan') && b.includes('biro'))) return 'DP';
  if (b.includes('logistik')) return 'DL'; if (b.includes('administrasi')) return 'DA'; if (b.includes('pengembangan')) return 'PD';
  if (b.includes('non kapal')) return 'NK'; if (b.includes('kapal selam') || b.includes('submarine')) return 'KS';
  if (b.includes('kapal permukaan') || b.includes('surface')) return 'KP'; if (b.includes('struktur') && b.includes('lambung')) return 'SL';
  if (b.includes('akomodasi')) return 'AK'; if (b.includes('perlengkapan') && b.includes('lambung')) return 'PL';
  if (b.includes('produksi') && b.includes('lambung')) return 'PR'; if (b.includes('propulsi')) return 'SP';
  if (b.includes('pengaturan') || b.includes('permesinan')) return 'PP'; if (b.includes('hvac') || b.includes('geladak')) return 'HV';
  if (b.includes('listrik') || b.includes('kelistrikan')) return 'SK'; if (b.includes('kontrol') || b.includes('otomasi')) return 'KO';
  if (b.includes('elektronika')) return 'SE'; if (b.includes('hps')) return 'HP';
  const words = b.replace(/biro|desain|dasar/gi, '').split(/\s+/).filter(Boolean);
  if (words.length >= 2) return (words[0][0] + words[1][0]).toUpperCase();
  if (words.length === 1 && words[0].length >= 2) return words[0].slice(0, 2).toUpperCase();
  return 'WO';
}

const SUBCON_WO_PREFIX_RE = /^(DP|DL|DA|PD|NK|KS|KP|SL|AK|PL|PR|SP|PP|HV|SK|KO|SE|HP|WO)\d+$/i;
const SUBCON_HISTORY_KEY = 'subcon_wo_history_v1';

function getDeptAndBiroOrder(biroName: string): { deptOrder: number; biroOrder: number } {
  for (let dIdx = 0; dIdx < (departmentsData || []).length; dIdx++) {
    const dept = departmentsData[dIdx];
    const bIdx = dept.biros.findIndex(b => isBiroMatch(b.name, biroName));
    if (bIdx !== -1) {
      return { deptOrder: dIdx + 1, biroOrder: bIdx + 1 };
    }
  }
  return { deptOrder: 1, biroOrder: 1 };
}

function generateAutoSubconJo(
  biroName: string,
  personName: string,
  subconMembersInBiro: ParsedMember[],
  existingTasksInBiro: TaskItem[] = []
): string {
  if (!biroName || !personName) return '';
  const { deptOrder, biroOrder } = getDeptAndBiroOrder(biroName);
  const personIdx = subconMembersInBiro.findIndex(p => cleanText(p.nama) === cleanText(personName));
  const personNum = String((personIdx >= 0 ? personIdx : 0) + 1).padStart(2, '0');
  const basePrefix = `${deptOrder}${biroOrder}${personNum}`;

  const personTasks = existingTasksInBiro.filter(t => cleanText(t.pic) === cleanText(personName));
  let maxSeq = personTasks.length;
  personTasks.forEach(t => {
    const joClean = String(t.jo || '').replace(/\D/g, '');
    if (joClean.startsWith(basePrefix) && joClean.length > basePrefix.length) {
      const suffix = parseInt(joClean.slice(basePrefix.length), 10);
      if (!isNaN(suffix) && suffix > maxSeq) maxSeq = suffix;
    }
  });
  const nextJoSeq = String(maxSeq + 1).padStart(2, '0');
  return `${basePrefix}${nextJoSeq}`;
}

function loadSubconHistoryLocal(): TaskItem[] {
  try {
    const raw = localStorage.getItem(SUBCON_HISTORY_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw);
    return Array.isArray(parsed) ? parsed : [];
  } catch { return []; }
}

function saveSubconHistoryLocal(items: TaskItem[]) {
  try {
    localStorage.setItem(SUBCON_HISTORY_KEY, JSON.stringify(items));
  } catch {}
}

function upsertSubconHistoryItem(item: TaskItem) {
  const list = loadSubconHistoryLocal();
  const idx = list.findIndex(x => x.id === item.id);
  if (idx >= 0) list[idx] = item;
  else list.push(item);
  saveSubconHistoryLocal(list);
}

function removeSubconHistoryItem(taskId: string) {
  const list = loadSubconHistoryLocal().filter(x => x.id !== taskId);
  saveSubconHistoryLocal(list);
}

const SUBCON_CUSTOM_DESC_KEY = 'subcon_custom_descriptions_v1';
const CUSTOM_DWG_NO_KEY = 'custom_drawing_numbers_v1';
const CUSTOM_DWG_NAME_KEY = 'custom_drawing_names_v1';

function loadCustomListByKey(storageKey: string): string[] {
  try {
    const raw = localStorage.getItem(storageKey);
    if (!raw) return [];
    const parsed = JSON.parse(raw);
    return Array.isArray(parsed) ? parsed.filter(x => typeof x === 'string' && x.trim()) : [];
  } catch { return []; }
}

function addCustomListByKey(storageKey: string, val: string): string[] {
  const trimmed = (val || '').trim();
  if (!trimmed) return loadCustomListByKey(storageKey);
  const list = loadCustomListByKey(storageKey);
  if (!list.some(x => cleanText(x) === cleanText(trimmed))) {
    list.push(trimmed);
    try {
      localStorage.setItem(storageKey, JSON.stringify(list));
    } catch {}
  }
  return list;
}

function loadCustomDescriptionsLocal(): string[] {
  return loadCustomListByKey(SUBCON_CUSTOM_DESC_KEY);
}

function addCustomDescriptionLocal(desc: string): string[] {
  return addCustomListByKey(SUBCON_CUSTOM_DESC_KEY, desc);
}

function cleanProjectString(raw: any): string {
  if (!raw) return '';
  let s = String(raw).replace(/[\u00A0\u200B\uFEFF\t\r\n\s]+/g, ' ').trim();
  s = s.replace(/[\.,;:\-_/\\\s]+$/, '').trim(); s = s.toUpperCase();
  s = s.replace(/([A-Z0-9])O(\d+)$/, '$10$2'); s = s.replace(/(\d)0P(\d)/, '$1OP$2');
  if (/^W[O0]{2,}\d+/.test(s)) s = 'W' + s.slice(1).replace(/[O0]/g, '0');
  return s.trim();
}

function getProjectNormKey(s: string): string {
  const k = (s || '').replace(/[^a-zA-Z0-9]/g, '').toLowerCase();
  return k.replace(/0/g, 'o');
}

// Kabiro hanya bisa MEMUAT (load) file, tidak bisa menyimpan (save/upload)
async function loadMasterFile(key: 'jobcard' | 'im4' | 'realisasi' | 'timeoff'): Promise<XLSX.WorkBook | null> {
  try {
    const { data, error } = await supabase.storage.from('master-files').download(`${key}.xlsx`);
    if (error || !data) return null;
    return XLSX.read(await data.arrayBuffer(), { type: 'array' });
  } catch { return null; }
}

async function fetchSafeWorkbook(paths: (string | undefined)[]): Promise<XLSX.WorkBook | null> {
  for (const p of paths) {
    if (!p) continue;
    try {
      const res = await fetch(p);
      if (res.ok) {
        const buf = await res.arrayBuffer();
        const bytes = new Uint8Array(buf.slice(0, 4));
        if (bytes[0] === 80 && bytes[1] === 75 && bytes[2] === 3 && bytes[3] === 4) {
          return XLSX.read(buf, { type: 'array' });
        }
      }
    } catch {}
  }
  return null;
}

export default function KabiroPage({ user, onLogout }: KabiroPageProps) {
  // State untuk memilih mode akses
  const [accessMode, setAccessMode] = useState<'landing' | 'organik' | 'subkon'>('landing');
  
  // State Navigasi
  const [selectedDept, setSelectedDept] = useState<Department | null>(null);
  const [selectedFormBiro, setSelectedFormBiro] = useState<SelectedFormPage | null>(null);
  const [formPageMode, setFormPageMode] = useState<'members' | 'form' | 'absensi'>('members');
  const [searchQuery, setSearchQuery] = useState('');
  const [showKpi, setShowKpi] = useState(false);
  
  // Subkon State
  const [subconSelectedDept, setSubconSelectedDept] = useState<Department | null>(null);
  const [subconSelectedBiro, setSubconSelectedBiro] = useState<string | null>(null);
  const [subconPageMode, setSubconPageMode] = useState<'members' | 'form' | 'release' | 'approval'>('members');
  const [subconSearch, setSubconSearch] = useState('');
  const [subconTimesheets, setSubconTimesheets] = useState<{
    id: string;
    code: string;
    user_id: string;
    user_name: string;
    date_start: string;
    date_end: string;
    unit_kerja: string;
    divisi: string;
    status: string;
    created_at?: string;
    lines: {
      id: string;
      timesheet_id: string;
      date: string;
      work_order_id?: string | null;
      work_order_code?: string | null;
      description?: string | null;
      effective_hours: number;
      overtime_hours: number;
      day?: string | null;
    }[];
  }[]>([]);
  const [isLoadingSubconTimesheets, setIsLoadingSubconTimesheets] = useState(false);
  const [updatingTimesheetId, setUpdatingTimesheetId] = useState<string | null>(null);
  const [expandedTimesheetIds, setExpandedTimesheetIds] = useState<Record<string, boolean>>({});
  const [timesheetStatusFilter, setTimesheetStatusFilter] = useState<'Submitted' | 'Approved' | 'all'>('Submitted');
  
  // State Data Master (Excel & Time Off)
  const [jobcardWorkbook, setJobcardWorkbook] = useState<XLSX.WorkBook | null>(null);
  const [im4Workbook, setIm4Workbook] = useState<XLSX.WorkBook | null>(null);
  const [realisasiWorkbook, setRealisasiWorkbook] = useState<XLSX.WorkBook | null>(null);
  const [timeOffWorkbook, setTimeOffWorkbook] = useState<XLSX.WorkBook | null>(null);
  const [sisaCuti, setSisaCuti] = useState<SisaCutiData | null>(null);
  
  // State Tasks & UI
  const [manualTasks, setManualTasks] = useState<{ [biroKey: string]: TaskItem[] }>({});
  const [expandedCards, setExpandedCards] = useState<Record<string, boolean>>({});
  const [editingTaskKode, setEditingTaskKode] = useState<{ [taskId: string]: string }>({});
  
  // State untuk Edit Task
  const [editingTask, setEditingTask] = useState<TaskItem | null>(null);
  const [editFormData, setEditFormData] = useState({
    project: '',
    taskName: '',
    drawingNumber: '',
    drawingName: '',
    startDate: '',
    endDate: '',
    releaseFinish: '',
    jo: '',
    kodeJc: '',
    rev: '0',
    release: '',
    type: 'Drawing',
  });
  
  // State Form
  const [formData, setFormData] = useState({
    nama: '', kodeProyek: '', taskName: '', drawingNumber: '', drawingName: '', startDate: '', endDate: '',
    pic: '', jo: '', rev: '0', realJo: '', release: '', type: 'Drawing',
  });
  
  // State Release & Drawing
  const [editingReleaseId, setEditingReleaseId] = useState<string | null>(null);
  const [editingReleaseVal, setEditingReleaseVal] = useState<string>('');
  const [editingReleaseFinishId, setEditingReleaseFinishId] = useState<string | null>(null);
  const [editingReleaseFinishVal, setEditingReleaseFinishVal] = useState<string>('');
  const [editingScoreId, setEditingScoreId] = useState<string | null>(null);
  const [editingScoreVal, setEditingScoreVal] = useState<string>('');
  const [excludingTask, setExcludingTask] = useState<TaskItem | null>(null);
  const [excludeCommentInput, setExcludeCommentInput] = useState<string>('');
  const [excludeScoreInput, setExcludeScoreInput] = useState<string>('');
  const [drawingControlMap, setDrawingControlMap] = useState<Record<string, DrawingControlRow[]>>({});
  const [activeDrawingSheetTitle, setActiveDrawingSheetTitle] = useState<string>('');
  const [isFetchingDrawing, setIsFetchingDrawing] = useState<boolean>(false);
  const [isSubmittingTask, setIsSubmittingTask] = useState<boolean>(false);
  const [customDescriptions, setCustomDescriptions] = useState<string[]>(() => loadCustomDescriptionsLocal());
  const [customDrawingNumbers, setCustomDrawingNumbers] = useState<string[]>(() => loadCustomListByKey(CUSTOM_DWG_NO_KEY));
  const [customDrawingNames, setCustomDrawingNames] = useState<string[]>(() => loadCustomListByKey(CUSTOM_DWG_NAME_KEY));

  // Load All Job Cards from Supabase (+ sinkronisasi riwayat Work Order Subkon di localStorage)
  const loadAllJobCards = useCallback(async () => {
    try {
      const data: any[] = [];
      let error: any = null;
      for (let from = 0; ; from += 1000) {
        const res = await supabase.from('job_cards').select('*').order('created_at', { ascending: true }).range(from, from + 999);
        if (res.error) { error = res.error; break; }
        data.push(...(res.data || []));
        if (!res.data || res.data.length < 1000) break;
      }
      const grouped: { [biroKey: string]: TaskItem[] } = {};
      const seenIds = new Set<string>();
      const localHistory = loadSubconHistoryLocal();

      if (!error && data) {
        data.forEach((row: any) => {
          const biroKey = cleanText(row.biro_name || '') || '__tanpabiro__';
          if (!grouped[biroKey]) grouped[biroKey] = [];
          const persistedRev = (row.rev !== undefined && row.rev !== null && String(row.rev).trim() !== '') ? String(row.rev) : getLocalRev(row.id, '0');
          const rawRelStr = (row.release !== undefined && row.release !== null) ? String(row.release).trim() : '';
          const scoreMatch = rawRelStr.match(/^SCORE:\s*([\d.]+)$/i);
          const persistedRelease = scoreMatch ? '' : (rawRelStr !== '' ? rawRelStr : getLocalRelease(row.id, ''));
          const dbScore = row.score !== undefined && row.score !== null && String(row.score).trim() !== ''
            ? Number(row.score)
            : (scoreMatch ? Number(scoreMatch[1]) : null);
          const persistedScore = dbScore !== null && !isNaN(dbScore) ? dbScore : null;
          const persistedReleaseFinish = (row.release_finish !== undefined && row.release_finish !== null && String(row.release_finish).trim() !== '')
            ? String(row.release_finish).trim()
            : getLocalReleaseFinish(row.id, '');
          const localExcl = getLocalExclude(row.id);
          const persistedExcluded = row.is_excluded !== undefined && row.is_excluded !== null
            ? Boolean(row.is_excluded)
            : localExcl.excluded;
          const persistedExcludeComment = (row.exclude_comment !== undefined && row.exclude_comment !== null && String(row.exclude_comment).trim() !== '')
            ? String(row.exclude_comment).trim()
            : localExcl.comment;
          const persistedHoldScore = (row.hold_score !== undefined && row.hold_score !== null && String(row.hold_score).trim() !== '')
            ? Number(row.hold_score)
            : localExcl.holdScore;
          const item: TaskItem = {
            id: row.id, biroName: row.biro_name || '', project: row.project || '', taskName: row.task_name || '',
            startDate: row.start_date || '', endDate: row.end_date || '', pic: row.pic || row.personil_name || '', jo: row.jo || '',
            kodeJc: row.kode_jc || '', rev: persistedRev, release: persistedRelease, releaseFinish: persistedReleaseFinish, realJo: row.real_jc || row.realJo || '',
            type: row.type || getLocalType(row.id, 'Drawing'),
            score: persistedScore,
            isExcluded: persistedExcluded,
            excludeComment: persistedExcludeComment,
            holdScore: persistedHoldScore !== null && !isNaN(persistedHoldScore) ? persistedHoldScore : null,
          };
          grouped[biroKey].push(item);
          seenIds.add(String(row.id));
          if (SUBCON_WO_PREFIX_RE.test(String(item.kodeJc || '').trim())) {
            upsertSubconHistoryItem(item);
          }
        });
      }

      // Gabungkan riwayat Work Order Subkon lokal yang belum ada di hasil query agar history tidak pernah hilang
      localHistory.forEach(item => {
        if (!item || !item.id || seenIds.has(String(item.id))) return;
        const biroKey = cleanText(item.biroName || '');
        if (!biroKey) return;
        if (!grouped[biroKey]) grouped[biroKey] = [];
        grouped[biroKey].push(item);
        seenIds.add(String(item.id));
      });

      setManualTasks(grouped);
    } catch {}
  }, []);

  // Initial Load Excel Files (Kabiro tetap bisa membaca data master)
  useEffect(() => {
    async function initMasterFiles() {
      try {
        let jcUrl = '';
        let im4Url = '';
        let realisasiUrl = '';

        const allGlobUrls = { ...excelGlobUrls, ...parentExcelGlobUrls };
        Object.entries(allGlobUrls).forEach(([path, url]) => {
          const pLower = path.toLowerCase();
          if (pLower.includes('jobcard') && !pLower.includes('realisasi')) jcUrl = url;
          else if (pLower.includes('im4') || pLower.includes('drawing') || pLower.includes('akses')) im4Url = url;
          else if (pLower.includes('realisasi')) realisasiUrl = url;
        });

        const [wbJc, wbIm4, wbRealisasi, wbTimeOff, scData] = await Promise.all([
          loadMasterFile('jobcard').then(wb => wb || fetchSafeWorkbook([jcUrl, '/JOBCARD_DESAIN.xlsx', './JOBCARD_DESAIN.xlsx'])),
          loadMasterFile('im4').then(wb => wb || fetchSafeWorkbook([im4Url, '/AKSES AKUN IM4 UNTUK MENU DRAWING CONTROL (1).xlsx', './AKSES AKUN IM4 UNTUK MENU DRAWING CONTROL (1).xlsx'])),
          loadMasterFile('realisasi').then(wb => wb || fetchSafeWorkbook([realisasiUrl, '/Realisasi JO.xlsx', './Realisasi JO.xlsx'])),
          loadMasterFile('timeoff').then(wb => wb || fetchSafeWorkbook([timeOffUrl, '/TIME_OFF_DIVISI_DESAIN.xlsx', './TIME_OFF_DIVISI_DESAIN.xlsx'])),
          fetchSisaCuti(),
        ]);

        if (wbJc) setJobcardWorkbook(wbJc);
        if (wbIm4) setIm4Workbook(wbIm4);
        if (wbRealisasi) setRealisasiWorkbook(wbRealisasi);
        if (wbTimeOff) setTimeOffWorkbook(wbTimeOff);
        if (scData) setSisaCuti(scData);
      } catch {}
    }
    initMasterFiles();
    loadAllJobCards();
  }, [loadAllJobCards]);

  // Parse Realisasi Map
  const parseValToNumber = (val: any): number => {
    if (val === null || val === undefined || val === '') return 0;
    if (typeof val === 'number') return isNaN(val) ? 0 : val;
    const str = String(val).trim().replace('%', '').replace(',', '.');
    const num = parseFloat(str);
    return isNaN(num) ? 0 : num;
  };

  const realisasiMap = useMemo(() => {
    const map = new Map<string, number>();
    if (!realisasiWorkbook) return map;
    const isAllowedState = (row: any[], cState: number, cTsState: number): boolean => {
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
    };
    try {
      realisasiWorkbook.SheetNames.forEach(sheetName => {
        const sheet = realisasiWorkbook.Sheets[sheetName]; if (!sheet) return;
        const rawRows: any[][] = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' }); if (rawRows.length === 0) return;
        let headerIdx = -1, jobcardCol = -1, effCol = -1, otCol = -1, cState = -1, cTsState = -1;
        for (let r = 0; r < Math.min(5, rawRows.length); r++) {
          const row = (rawRows[r] || []).map(v => String(v).replace(/\s*\/\s*/g, '/').replace(/\s+/g, ' ').trim().toLowerCase());
          let jcIdx = row.findIndex(c => c === 'work order/job card/display name' || c === 'job card/display name' || c === 'jobcard/display name');
          if (jcIdx === -1) jcIdx = row.findIndex(c => c.includes('jobcard') && !c.includes('task') && !c.includes('state'));
          if (jcIdx === -1) jcIdx = row.findIndex(c => c.includes('jobcard'));
          const eIdx = row.findIndex(c => c.includes('effective'));
          const oIdx = row.findIndex(c => c.includes('overtime'));
          if (jcIdx !== -1 && (eIdx !== -1 || oIdx !== -1)) {
            headerIdx = r; jobcardCol = jcIdx; effCol = eIdx; otCol = oIdx;
            cState = row.findIndex(c => c === 'state');
            cTsState = row.findIndex(c => c === 'project timesheet/state' || c === 'timesheet/state');
            break;
          }
        }
        if (jobcardCol === -1) jobcardCol = 16; if (effCol === -1) effCol = 11; if (otCol === -1) otCol = 12;
        for (let r = Math.max(headerIdx + 1, 1); r < rawRows.length; r++) {
          const row = rawRows[r]; if (!row) continue;
          if (!isAllowedState(row, cState, cTsState)) continue;
          const rawJc = String(row[jobcardCol] || '').trim();
          if (!rawJc || rawJc.toLowerCase() === 'nan' || rawJc.toLowerCase().includes('jobcard')) continue;
          const eff = effCol !== -1 ? parseValToNumber(row[effCol]) : 0;
          const ot = otCol !== -1 ? parseValToNumber(row[otCol]) : 0;
          const total = eff + ot;
          const key = cleanText(rawJc); if (key) map.set(key, (map.get(key) || 0) + total);
        }
      });
    } catch {}
    return map;
  }, [realisasiWorkbook]);

  // Parse IM4 Members
  const allParsedFromExcel = useMemo<ParsedMember[]>(() => {
    if (!im4Workbook) return [];
    try {
      const sheetName = im4Workbook.SheetNames.find(s => s.toLowerCase().includes('education')) || im4Workbook.SheetNames[0];
      const sheet = im4Workbook.Sheets[sheetName]; if (!sheet) return [];
      const rawRows: any[][] = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });
      let headerIdx = -1;
      for (let r = 0; r < Math.min(15, rawRows.length); r++) {
        const rowVals = (rawRows[r] || []).map(v => String(v).trim().toLowerCase());
        if (rowVals.includes('nama') && (rowVals.includes('nip') || rowVals.includes('status') || rowVals.includes('jabatan'))) { headerIdx = r; break; }
      }
      if (headerIdx === -1) return [];
      const headers = rawRows[headerIdx].map(v => String(v).trim().toLowerCase());
      const namaCol = headers.findIndex(h => h === 'nama');
      const nipCol = headers.findIndex(h => h === 'nip');
      const statusCol = headers.findIndex(h => h === 'status');
      const unitCol = headers.findIndex(h => h.includes('unit'));
      const jabatanCol = headers.findIndex(h => h.includes('jabatan'));
      let currentDept = '', currentBiro = '';
      const results: ParsedMember[] = [];
      for (let r = headerIdx + 1; r < rawRows.length; r++) {
        const row = rawRows[r]; if (!row) continue;
        const nama = String(row[namaCol] || '').trim(); if (!nama || nama.toLowerCase() === 'nan' || nama.toLowerCase() === 'nama') continue;
        const nip = String(row[nipCol] || '').trim();
        const statusRaw = String(row[statusCol] || '').trim();
        const unit = String(row[unitCol] || '').trim();
        const jabatan = String(row[jabatanCol] || '').trim();
        if (jabatan.toLowerCase().includes('kepala divisi')) { currentDept = 'Div. Desain'; currentBiro = 'Div. Desain'; } 
        else if (jabatan.toLowerCase().includes('kepala departemen') || jabatan.toLowerCase().includes('kadep')) {
          if (unit && unit.toLowerCase() !== 'nan') currentDept = unit; else currentDept = jabatan; currentBiro = `Staf ${currentDept}`;
        } else if (jabatan.toLowerCase().includes('kepala biro') || jabatan.toLowerCase().includes('kabiro')) {
          currentBiro = jabatan.replace(/Kepala Biro/gi, 'Biro').replace(/Kabiro/gi, 'Biro').trim();
          if (unit && unit.toLowerCase() !== 'nan') currentDept = unit;
        }
        results.push({ nama, nip, status: statusRaw || 'PKWTT', jabatan, biro: currentBiro, dept: currentDept });
      }
      return results;
    } catch { return []; }
  }, [im4Workbook]);

  // Sinkronkan otomatis data Realisasi JO (yang tampil di KPI) ke job_cards agar langsung muncul di halaman Anggota
  useEffect(() => {
    if (!realisasiWorkbook || allParsedFromExcel.length === 0) return;
    let cancelled = false;
    syncRealisasiToJobCards({
      realisasiWorkbook,
      members: allParsedFromExcel,
    }).then(insertedCount => {
      if (!cancelled && insertedCount > 0) {
        loadAllJobCards();
      }
    });
    return () => { cancelled = true; };
  }, [realisasiWorkbook, allParsedFromExcel, loadAllJobCards]);

  // Deteksi Biro dan Departemen milik Kabiro yang sedang login
  const detectedKabiroInfo = useMemo(() => {
    if (!user) return null;
    const cleanUserNip = String(user.nip || '').trim().replace(/\s+/g, '');
    const cleanUserNama = cleanText(user.nama || '');

    // Cari dari data IM4 yang ter-parse
    const found = allParsedFromExcel.find(p => {
      const pNip = String(p.nip || '').trim().replace(/\s+/g, '');
      const pNama = cleanText(p.nama || '');
      return (cleanUserNip && pNip === cleanUserNip) || (pNama && cleanUserNama && (pNama === cleanUserNama || pNama.includes(cleanUserNama) || cleanUserNama.includes(pNama)));
    });

    if (found && found.biro) {
      const deptMatch = (departmentsData || []).find(d => {
        return isBiroMatch(d.name, found.dept || '') || d.biros.some(b => isBiroMatch(b.name, found.biro));
      });
      const biroMatch = deptMatch?.biros.find(b => isBiroMatch(b.name, found.biro));
      return {
        dept: deptMatch || null,
        deptName: deptMatch?.name || found.dept || 'Departemen Perencanaan Desain',
        biroName: biroMatch?.name || found.biro,
        jabatan: found.jabatan || 'Kepala Biro',
      };
    }

    // Fallback spesifik jika NIP Dian Nuur Arina
    if (cleanUserNip === '105204676' || cleanUserNama.includes('diannuur')) {
      const deptMatch = (departmentsData || []).find(d => d.name.toLowerCase().includes('perencanaan'));
      const biroMatch = deptMatch?.biros.find(b => b.name.toLowerCase().includes('logistik'));
      return {
        dept: deptMatch || null,
        deptName: deptMatch?.name || 'Departemen Perencanaan Desain',
        biroName: biroMatch?.name || 'Biro Dukungan Logistik Terpadu',
        jabatan: 'Kepala Biro Dukungan Logistik Terpadu',
      };
    }

    return null;
  }, [user, allParsedFromExcel]);

  const dynamicOutsourcingList = useMemo(() => {
    return allParsedFromExcel.filter(p => p.status.toLowerCase().includes('outsourcing'));
  }, [allParsedFromExcel]);

  const getSubconMembersForBiro = useCallback((biroName: string) => {
    return dynamicOutsourcingList.filter(os => isBiroMatch(os.biro, biroName));
  }, [dynamicOutsourcingList]);

  const getSubconCountForDept = useCallback((deptName: string): number => {
    try {
      const dept = (departmentsData || []).find(d => d.name === deptName);
      if (!dept) return 0;
      const uniq = new Set<string>();
      dept.biros.forEach(biro => {
        getSubconMembersForBiro(biro.name).forEach(p => uniq.add(p.nip || p.nama));
      });
      return uniq.size;
    } catch { return 0; }
  }, [getSubconMembersForBiro]);

  const getBiroMembers = useCallback((biroName: string) => {
    const list = allParsedFromExcel.filter(p =>
      isBiroMatch(p.biro, biroName) &&
      !p.status.toLowerCase().includes('outsourcing') &&
      !isPimpinanDivDept(p.jabatan)
    );
    if (list.length === 0 && user && user.nama && isBiroMatch(detectedKabiroInfo?.biroName || '', biroName)) {
      return [{
        nama: user.nama,
        nip: user.nip || '',
        status: 'PKWTT',
        jabatan: detectedKabiroInfo?.jabatan || 'Kepala Biro',
        biro: biroName,
        dept: detectedKabiroInfo?.deptName || '',
      }];
    }
    return list;
  }, [allParsedFromExcel, user, detectedKabiroInfo]);

  const allDeptMembers = useMemo(() => {
    if (!selectedDept) return [];
    const kadeps = getKadepForDept(allParsedFromExcel, selectedDept.name);
    const biroMembers = selectedDept.biros.flatMap(biro => getBiroMembers(biro.name));
    const seen = new Set<string>();
    return [...kadeps, ...biroMembers].filter(p => {
      const id = p.nip || p.nama;
      if (seen.has(id)) return false;
      seen.add(id);
      return true;
    });
  }, [selectedDept, allParsedFromExcel, getBiroMembers]);

  const toggleAccordion = (cardKey: string) => {
    setExpandedCards(prev => ({ ...prev, [cardKey]: !prev[cardKey] }));
  };

  // Handler untuk membuka modal edit
  const handleOpenEdit = (task: TaskItem) => {
    const parts = splitTaskToDrawingParts(task.taskName || '');
    setEditingTask(task);
    setEditFormData({
      project: task.project || '',
      taskName: task.taskName || '',
      drawingNumber: parts.drawingNumber,
      drawingName: parts.drawingName,
      startDate: task.startDate || '',
      endDate: task.endDate || '',
      releaseFinish: task.releaseFinish || getLocalReleaseFinish(task.id, ''),
      jo: task.jo || '',
      kodeJc: task.kodeJc || '',
      rev: task.rev || '0',
      release: task.release || '',
      type: task.type || getLocalType(task.id, 'Drawing'),
    });
    if (task.project) fetchDrawingControlForProject(task.project);
  };

  // Handler untuk menyimpan perubahan edit
  const handleSaveEdit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!editingTask) return;

    const combinedTaskName = (editFormData.taskName && editFormData.taskName.trim())
      ? editFormData.taskName.trim()
      : (combineDrawingParts(editFormData.drawingNumber, editFormData.drawingName) || '-');
    const revVal = (editFormData.rev && editFormData.rev.trim() !== '') ? editFormData.rev.trim() : '0';
    const releaseVal = editFormData.release ? editFormData.release.trim() : '';
    const releaseFinishVal = editFormData.releaseFinish ? editFormData.releaseFinish.trim() : '';
    const typeVal = editFormData.type || 'Drawing';

    const updatePayload: any = {
      project: editFormData.project,
      project_code: editFormData.project,
      task_name: combinedTaskName,
      start_date: editFormData.startDate,
      end_date: editFormData.endDate,
      jo: editFormData.jo,
      kode_jc: editFormData.kodeJc,
      rev: revVal,
      release: releaseVal,
      release_finish: releaseFinishVal,
      type: typeVal,
    };

    let { error } = await supabase
      .from('job_cards')
      .update(updatePayload)
      .eq('id', editingTask.id);

    if (error) {
      const msg = `${error.message || ''} ${(error as any).details || ''}`.toLowerCase();
      if (msg.includes('rev')) delete updatePayload.rev;
      if (msg.includes('release_finish')) delete updatePayload.release_finish;
      else if (msg.includes('release')) delete updatePayload.release;
      if (msg.includes('type')) delete updatePayload.type;
      if (msg.includes('rev') || msg.includes('release') || msg.includes('type')) {
        const retry = await supabase.from('job_cards').update(updatePayload).eq('id', editingTask.id);
        error = retry.error;
        if (!error && !('type' in updatePayload)) {
          await supabase.from('job_cards').update({ type: typeVal }).eq('id', editingTask.id);
        }
      }
    }

    if (error) {
      alert('Gagal mengupdate: ' + error.message);
      return;
    }

    saveLocalRelease(editingTask.id, releaseVal);
    saveLocalReleaseFinish(editingTask.id, releaseFinishVal);
    saveLocalType(editingTask.id, typeVal);

    const updatedItem: TaskItem = {
      ...editingTask,
      project: editFormData.project,
      taskName: combinedTaskName,
      startDate: editFormData.startDate,
      endDate: editFormData.endDate,
      jo: editFormData.jo,
      kodeJc: editFormData.kodeJc,
      rev: revVal,
      release: releaseVal,
      releaseFinish: releaseFinishVal,
      type: typeVal,
    };
    if (accessMode === 'subkon' || SUBCON_WO_PREFIX_RE.test(String(updatedItem.kodeJc || '').trim())) {
      upsertSubconHistoryItem(updatedItem);
    }

    setManualTasks(prev => {
      const updated = { ...prev };
      Object.keys(updated).forEach(k => {
        updated[k] = updated[k].map(t => {
          if (t.id === editingTask.id) {
            return updatedItem;
          }
          return t;
        });
      });
      return updated;
    });

    setEditingTask(null);
    alert('Penugasan berhasil diperbarui!');
    loadAllJobCards();
  };

  // Handler untuk delete task
  const handleDeleteTask = async (taskId: string) => {
    if (window.confirm('Apakah Anda yakin ingin menghapus tugas ini?')) {
      const { error } = await supabase.from('job_cards').delete().eq('id', taskId);
      if (error) {
        alert('Gagal menghapus: ' + error.message);
        return;
      }
      removeSubconHistoryItem(taskId);
      
      setManualTasks(prev => {
        const updated = { ...prev };
        Object.keys(updated).forEach(k => {
          updated[k] = updated[k].filter(t => t.id !== taskId);
        });
        return updated;
      });
      
      alert('Tugas berhasil dihapus!');
      loadAllJobCards();
    }
  };

  // Fetch Drawing Control (langsung masuk ke file proyek terpilih dan mencari tab Drawing Control / DRAWING CONTROL / drawin control)
  const fetchDrawingControlForProject = useCallback(async (projectCode: string) => {
    const cleanProj = cleanText(projectCode); if (!cleanProj) return;
    setIsFetchingDrawing(true);
    try {
      const rows = await fetchDrawingControlRowsForProject(projectCode);
      if (rows.length > 0) {
        setDrawingControlMap(prev => ({ ...prev, [cleanProj]: rows }));
        const match = findMatchingDriveSheet(projectCode);
        setActiveDrawingSheetTitle((match?.title || projectCode).replace(/^drawing\s+control\s+/i, '').replace(/\.xlsx?$/i, '').trim());
      }
    } finally {
      setIsFetchingDrawing(false);
    }
  }, []);

  const handleProjectChange = (newProject: string) => {
    setFormData(prev => ({
      ...prev,
      kodeProyek: newProject,
      taskName: '',
      drawingNumber: '',
      drawingName: '',
      rev: '0',
      startDate: '',
      endDate: '',
      jo: '',
      release: '',
    }));
    fetchDrawingControlForProject(newProject);
  };

  const handleDrawingNumberChange = (selectedNoDwg: string) => {
    const cleanProj = cleanText(formData.kodeProyek || '');
    const rowsForThisProj = drawingControlMap[cleanProj] || [];
    const prevWasDc = Boolean(
      formData.drawingNumber &&
      rowsForThisProj.some(r => cleanText(r.noDwg) === cleanText(formData.drawingNumber))
    );
    const prevDcPlan = prevWasDc
      ? findDrawingPlanInfo(rowsForThisProj, formData.drawingNumber, formData.drawingName, formData.rev)
      : null;

    let nextName = formData.drawingName;
    let autoRelease = '';
    let autoRev = formData.rev || '0';
    let autoStart = prevDcPlan?.planStart ? '' : formData.startDate;
    let autoEnd = prevWasDc ? '' : formData.endDate;
    let autoJo = prevDcPlan?.jo ? '' : formData.jo;
    let matchedInDc = false;
    let dcPlanFinish = '';

    const cNo = cleanText(selectedNoDwg);
    if (cNo && rowsForThisProj.length > 0) {
      const matchingRows = rowsForThisProj.filter(r => cleanText(r.noDwg) === cNo);
      if (matchingRows.length > 0) {
        matchedInDc = true;
        // Ambil revisi terakhir apabila nomor drawing muncul lebih dari 1 kali di Drawing Control
        const matchAny = matchingRows[matchingRows.length - 1];
        if (matchAny) {
          if (matchAny.drawingName) nextName = matchAny.drawingName;
          else if (prevWasDc) nextName = '';
          if (matchAny.finishDate) autoRelease = parseToStandardDate(matchAny.finishDate);
          autoRev = (matchAny.rev !== undefined && matchAny.rev !== '') ? matchAny.rev : '0';
          const plan = findDrawingPlanInfo(rowsForThisProj, selectedNoDwg, nextName, autoRev);
          if (plan.planStart) autoStart = plan.planStart;
          if (plan.jo) autoJo = plan.jo;
          if (plan.planFinish) dcPlanFinish = plan.planFinish;
        }
      }
    } else if (selectedNoDwg && (!nextName || !cNo)) {
      const parts = splitTaskToDrawingParts(selectedNoDwg);
      if (parts.drawingNumber && parts.drawingName) {
        selectedNoDwg = parts.drawingNumber;
        nextName = parts.drawingName;
      }
    }
    // Jika di Drawing Control ada Plan Finish, gunakan Plan Finish dari Drawing Control.
    // Jika di Drawing Control Plan Finish kosong tapi ada Plan JO & Plan Start, hitung otomatis Plan Finish.
    if (dcPlanFinish) {
      autoEnd = dcPlanFinish;
    } else {
      const effectiveStart = autoStart;
      const calcFinish = effectiveStart && autoJo ? calculatePlanFinish(effectiveStart, autoJo) : '';
      autoEnd = calcFinish || (matchedInDc ? '' : autoEnd);
    }
    const combined = combineDrawingParts(selectedNoDwg, nextName);
    setFormData(prev => ({
      ...prev,
      drawingNumber: selectedNoDwg,
      drawingName: nextName,
      taskName: combined,
      startDate: autoStart,
      endDate: autoEnd,
      jo: autoJo,
      release: autoRelease || (matchedInDc ? '' : prev.release),
      rev: autoRev,
    }));
  };

  const handleDrawingNameChange = (selectedName: string) => {
    const cleanProj = cleanText(formData.kodeProyek || '');
    const rowsForThisProj = drawingControlMap[cleanProj] || [];
    const prevWasDc = Boolean(
      formData.drawingNumber &&
      rowsForThisProj.some(r => cleanText(r.noDwg) === cleanText(formData.drawingNumber))
    );
    const prevDcPlan = prevWasDc
      ? findDrawingPlanInfo(rowsForThisProj, formData.drawingNumber, formData.drawingName, formData.rev)
      : null;

    let nextNo = formData.drawingNumber;
    let autoRelease = '';
    let autoRev = formData.rev || '0';
    let autoStart = prevDcPlan?.planStart ? '' : formData.startDate;
    let autoEnd = prevWasDc ? '' : formData.endDate;
    let autoJo = prevDcPlan?.jo ? '' : formData.jo;
    let matchedInDc = false;
    let dcPlanFinish = '';

    const cName = cleanText(selectedName);
    if (cName && rowsForThisProj.length > 0) {
      const matchingRows = rowsForThisProj.filter(r => cleanText(r.drawingName) === cName);
      if (matchingRows.length > 0) {
        matchedInDc = true;
        // Ambil revisi terakhir apabila nama/nomor drawing muncul lebih dari 1 kali di Drawing Control
        const matchAny = matchingRows[matchingRows.length - 1];
        if (matchAny) {
          if (matchAny.noDwg) nextNo = matchAny.noDwg;
          if (matchAny.finishDate) autoRelease = parseToStandardDate(matchAny.finishDate);
          autoRev = (matchAny.rev !== undefined && matchAny.rev !== '') ? matchAny.rev : '0';
          const plan = findDrawingPlanInfo(rowsForThisProj, nextNo, selectedName, autoRev);
          if (plan.planStart) autoStart = plan.planStart;
          if (plan.jo) autoJo = plan.jo;
          if (plan.planFinish) dcPlanFinish = plan.planFinish;
        }
      }
    } else if (selectedName && !nextNo) {
      const parts = splitTaskToDrawingParts(selectedName);
      if (parts.drawingNumber && parts.drawingName) {
        nextNo = parts.drawingNumber;
        selectedName = parts.drawingName;
      }
    }
    // Jika di Drawing Control ada Plan Finish, gunakan Plan Finish dari Drawing Control.
    // Jika di Drawing Control Plan Finish kosong tapi ada Plan JO & Plan Start, hitung otomatis Plan Finish.
    if (dcPlanFinish) {
      autoEnd = dcPlanFinish;
    } else {
      const effectiveStart = autoStart;
      const calcFinish = effectiveStart && autoJo ? calculatePlanFinish(effectiveStart, autoJo) : '';
      autoEnd = calcFinish || (matchedInDc ? '' : autoEnd);
    }
    const combined = combineDrawingParts(nextNo, selectedName);
    setFormData(prev => ({
      ...prev,
      drawingNumber: nextNo,
      drawingName: selectedName,
      taskName: combined,
      startDate: autoStart,
      endDate: autoEnd,
      jo: autoJo,
      release: autoRelease || (matchedInDc ? '' : prev.release),
      rev: autoRev,
    }));
  };

  const handleDeskripsiChange = (selectedDesc: string) => {
    const parts = splitTaskToDrawingParts(selectedDesc);
    const cleanProj = cleanText(formData.kodeProyek || '');
    const rowsForThisProj = drawingControlMap[cleanProj] || [];
    let autoRelease = ''; let autoRev = formData.rev || '0';
    if (rowsForThisProj.length > 0 && selectedDesc) {
      const cleanTarget = cleanText(selectedDesc);
      const currentFormRev = String(formData.rev || '0').trim();
      const exactMatch = rowsForThisProj.find(r => {
        const cFull = cleanText(r.fullDeskripsi); const cDwg = cleanText(r.noDwg); const cName = cleanText(r.drawingName);
        const rowRev = String(r.rev || '0').trim();
        const isRevMatch = rowRev === currentFormRev;
        const isNameMatch = cleanTarget.includes(cDwg) || cleanTarget.includes(cName) || cFull.includes(cleanTarget) || cleanTarget.includes(cFull);
        return isNameMatch && isRevMatch;
      });
      if (exactMatch && exactMatch.finishDate) { autoRelease = parseToStandardDate(exactMatch.finishDate); if (exactMatch.rev) autoRev = exactMatch.rev; }
      else { autoRelease = ''; }
    }
    setFormData(prev => ({
      ...prev,
      taskName: selectedDesc,
      drawingNumber: parts.drawingNumber || prev.drawingNumber,
      drawingName: parts.drawingName || selectedDesc,
      release: autoRelease,
      rev: autoRev,
    }));
  };

  const handleQuickSaveRelease = async (taskId: string, newVal: string) => {
    const cleanDate = parseToStandardDate(newVal);
    saveLocalRelease(taskId, cleanDate);
    try { await supabase.from('job_cards').update({ release: cleanDate }).eq('id', taskId); } catch {}
    setManualTasks(prev => {
      const updated = { ...prev };
      Object.keys(updated).forEach(k => { updated[k] = updated[k].map(t => t.id === taskId ? { ...t, release: cleanDate } : t); });
      return updated;
    });
    setEditingReleaseId(null);
  };

  const handleSyncReleaseFromDrive = async (task: TaskItem) => {
    if (isCorpProject(task.project)) {
      if (String(task.type || 'Drawing').trim().toLowerCase() !== 'drawing') {
        alert('Proyek CORP2026 hanya disinkronkan ke Drawing Control untuk Type Drawing.');
        return;
      }
      const { release, project } = await findCorpDrawingRelease(task.taskName, task.rev || '0');
      if (release) {
        await handleQuickSaveRelease(task.id, release);
        alert(`Berhasil sinkronisasi dari Google Drive (${project}): ${formatDisplayDate(release)}`);
      } else {
        alert(`Tidak ditemukan NO DWG + DRAWING NAME yang sama dengan FINISH DATE terisi di Drawing Control (${project || 'semua spreadsheet'}) untuk "${task.taskName}" Rev ${task.rev || '0'}.`);
      }
      return;
    }
    const effProj = resolveDrawingProject(task.project, task.taskName);
    const projectsToTry = (!isCorpProject(effProj) && effProj) ? [effProj] : ALL_DRIVE_PROJECT_KEYS;
    const cleanTarget = cleanText(task.taskName);
    const currentTaskRev = String(task.rev || '0').trim();

    for (const proj of projectsToTry) {
      const cleanProj = cleanText(proj);
      let rows = drawingControlMap[cleanProj];
      if (!rows || rows.length === 0) {
        rows = await fetchDrawingControlRowsForProject(proj);
        if (rows.length > 0) {
          const fetched = rows;
          setDrawingControlMap(prev => ({ ...prev, [cleanProj]: fetched }));
        }
      }
      if (rows && rows.length > 0) {
        const exactMatch = rows.find(r => {
          const cFull = cleanText(r.fullDeskripsi); const cDwg = cleanText(r.noDwg); const cName = cleanText(r.drawingName);
          const rowRev = String(r.rev || '0').trim();
          const isRevMatch = rowRev === currentTaskRev;
          const isNameMatch = (cDwg && cleanTarget.includes(cDwg)) || (cName && cleanTarget.includes(cName)) || (cFull && (cFull.includes(cleanTarget) || cleanTarget.includes(cFull)));
          return isNameMatch && isRevMatch && parseToStandardDate(r.finishDate);
        });
        if (exactMatch && exactMatch.finishDate) {
          const standardDate = parseToStandardDate(exactMatch.finishDate);
          await handleQuickSaveRelease(task.id, standardDate);
          alert(`Berhasil sinkronisasi dari Google Drive (${proj}): ${formatDisplayDate(standardDate)}`);
          return;
        }
      }
    }
    alert(`Tidak ditemukan data FINISH DATE di Google Drive (${!isCorpProject(effProj) ? effProj : 'semua proyek Drawing Control'}) untuk gambar "${task.taskName}" dengan Rev ${task.rev}.`);
  };

  const handleSubmitForm = async (e: React.FormEvent) => {
    e.preventDefault();
    if (isSubmittingTask) return;
    const activeBiro = accessMode === 'subkon' ? subconSelectedBiro : selectedFormBiro?.biroName;
    if (!activeBiro) return;
    setIsSubmittingTask(true);
    try {
      let validBiroId: string | null = null;
      const { data: biroList } = await supabase.from('biros').select('id, name');
      if (biroList && biroList.length > 0) {
        const found = biroList.find(b => isBiroMatch(b.name, activeBiro));
        validBiroId = found ? found.id : biroList[0].id;
      }
      const biroKey = cleanText(activeBiro);
      const currentList = manualTasks[biroKey] || [];
      let autoKode = '';
      const resolvedJo = accessMode === 'subkon'
        ? (formData.jo || generateAutoSubconJo(activeBiro, formData.nama, getSubconMembersForBiro(activeBiro), currentList))
        : formData.jo;
      const combinedTaskName = (formData.taskName && formData.taskName.trim())
        ? formData.taskName.trim()
        : (combineDrawingParts(formData.drawingNumber, formData.drawingName) || '-');
      if (formData.drawingNumber.trim()) {
        setCustomDrawingNumbers(addCustomListByKey(CUSTOM_DWG_NO_KEY, formData.drawingNumber.trim()));
      }
      if (formData.drawingName.trim()) {
        setCustomDrawingNames(addCustomListByKey(CUSTOM_DWG_NAME_KEY, formData.drawingName.trim()));
      }
      if (accessMode === 'subkon') {
        const prefix = getBiroPrefix(activeBiro);
        const existingNums = currentList
          .map(t => {
            const m = String(t.kodeJc || '').trim().toUpperCase().match(new RegExp(`^${prefix}(\\d+)$`));
            return m ? parseInt(m[1], 10) : 0;
          })
          .filter(n => !isNaN(n) && n > 0);
        const nextWoNum = existingNums.length > 0 ? Math.max(...existingNums) + 1 : 1;
        autoKode = `${prefix}${nextWoNum}`;
        if (combinedTaskName.trim()) {
          setCustomDescriptions(addCustomDescriptionLocal(combinedTaskName.trim()));
        }
      }
      const revVal = (formData.rev && formData.rev.trim() !== '') ? formData.rev.trim() : '0';
      const releaseVal = formData.release ? formData.release.trim() : '';
      const typeVal = formData.type || 'Drawing';
      const insertPayload: any = {
        biro_id: validBiroId, biro_name: activeBiro, personil_name: formData.nama, project_code: formData.kodeProyek,
        project: formData.kodeProyek, task_name: combinedTaskName, start_date: formData.startDate, end_date: formData.endDate,
        pic: formData.nama, jo: resolvedJo, kode_jc: autoKode, status: accessMode === 'subkon' ? 'approved' : 'pending',
        rev: revVal, release: releaseVal, type: typeVal,
      };
      let insertedRow: any = null;
      const { data: resData, error } = await supabase.from('job_cards').insert(insertPayload).select().single();
      if (error) {
        const msg = `${error.message || ''} ${(error as any).details || ''}`.toLowerCase();
        if (msg.includes('rev')) delete insertPayload.rev;
        if (msg.includes('release')) delete insertPayload.release;
        if (msg.includes('type')) delete insertPayload.type;
        if (!msg.includes('rev') && !msg.includes('release') && !msg.includes('type')) {
          delete insertPayload.rev; delete insertPayload.release;
        }
        const { data: retryData, error: retryError } = await supabase.from('job_cards').insert(insertPayload).select().single();
        if (retryError) { alert('Gagal simpan: ' + retryError.message); return; }
        insertedRow = retryData;
        if (insertedRow?.id && !('type' in insertPayload)) {
          await supabase.from('job_cards').update({ type: typeVal }).eq('id', insertedRow.id);
        }
      } else { insertedRow = resData; }
      saveLocalType(insertedRow.id, typeVal);
      
      const newTask: TaskItem = {
        id: insertedRow.id, biroName: activeBiro, project: formData.kodeProyek, taskName: combinedTaskName,
        startDate: formData.startDate, endDate: formData.endDate, pic: formData.nama, jo: resolvedJo,
        kodeJc: autoKode, rev: revVal, release: releaseVal, type: typeVal,
      };
      if (accessMode === 'subkon') {
        upsertSubconHistoryItem(newTask);
      }
      setManualTasks({ ...manualTasks, [biroKey]: [...currentList, newTask] });
      setExpandedCards(prev => ({ ...prev, [formData.nama]: true }));
      setFormData({ nama: '', kodeProyek: '', taskName: '', drawingNumber: '', drawingName: '', startDate: '', endDate: '', pic: '', jo: '', rev: '0', realJo: '', release: '', type: 'Drawing' });
      if (accessMode === 'subkon') {
        alert(`Tugas tersimpan! Work Order "${autoKode}" (Nomor JO: ${resolvedJo}) langsung terbit dan tersimpan di History.`);
      } else {
        alert('Tugas berhasil disimpan!');
      }
      await loadAllJobCards();
    } catch {
      alert('Koneksi database bermasalah.');
    } finally {
      setIsSubmittingTask(false);
    }
  };

  const handleSaveKodeJcForTask = async (taskId: string) => {
    const inputVal = (editingTaskKode[taskId] || '').trim().toUpperCase();
    if (!inputVal) return;
    const { error } = await supabase.from('job_cards').update({ kode_jc: inputVal, status: 'approved' }).eq('id', taskId);
    if (error) { alert('Gagal simpan Jobcard: ' + error.message); return; }
    setManualTasks(prev => {
      const updated = { ...prev };
      Object.keys(updated).forEach(k => { updated[k] = updated[k].map(t => t.id === taskId ? { ...t, kodeJc: inputVal } : t); });
      return updated;
    });
    setEditingTaskKode(prev => { const next = { ...prev }; delete next[taskId]; return next; });
    loadAllJobCards();
  };

  // Helper untuk memeriksa apakah suatu biro adalah milik Kabiro yang sedang login
  const isMyBiro = useCallback((biroName: string) => {
    if (!detectedKabiroInfo) return true; // jika bukan kabiro terdeteksi, default allow
    return isBiroMatch(biroName, detectedKabiroInfo.biroName);
  }, [detectedKabiroInfo]);

  // Helper untuk memeriksa apakah suatu departemen adalah milik Kabiro yang sedang login
  const isMyDept = useCallback((deptName: string) => {
    if (!detectedKabiroInfo) return true;
    if (detectedKabiroInfo.dept && detectedKabiroInfo.dept.name === deptName) return true;
    return isBiroMatch(deptName, detectedKabiroInfo.deptName);
  }, [detectedKabiroInfo]);

  // Semua departemen tetap ditampilkan
  const filteredDepartments = (departmentsData || []).filter(dept => dept.name.toLowerCase().includes(searchQuery.toLowerCase()));
  const filteredSubconDepartments = (departmentsData || []).filter(dept => dept.name.toLowerCase().includes(subconSearch.toLowerCase()));
  
  const currentActiveBiroName = useMemo(() => {
    if (accessMode === 'subkon') return subconSelectedBiro || '';
    return selectedFormBiro?.biroName || '';
  }, [accessMode, subconSelectedBiro, selectedFormBiro]);

  const currentActiveBiroKey = useMemo(() => cleanText(currentActiveBiroName), [currentActiveBiroName]);
  const currentActiveBiroTasks = useMemo(() => {
    if (!currentActiveBiroName) return [];
    const seen = new Set<string>();
    const list: TaskItem[] = [];
    Object.entries(manualTasks).forEach(([k, tasks]) => {
      if (k === currentActiveBiroKey || tasks.some(t => isBiroMatch(t.biroName, currentActiveBiroName))) {
        tasks.forEach(t => {
          if (!seen.has(t.id)) { seen.add(t.id); list.push(t); }
        });
      }
    });
    return list;
  }, [manualTasks, currentActiveBiroKey, currentActiveBiroName]);

  // Gabungan seluruh tugas organik lintas biro agar data Import Data Terpadu (Reset) selalu tampil sesuai nama personil
  const allOrganicTasksList = useMemo(() => {
    const seen = new Set<string>();
    const list: TaskItem[] = [];
    Object.values(manualTasks).forEach(tasks => {
      tasks.forEach(t => {
        if (SUBCON_WO_PREFIX_RE.test(String(t.kodeJc || '').trim())) return;
        if (!seen.has(t.id)) { seen.add(t.id); list.push(t); }
      });
    });
    return list;
  }, [manualTasks]);

  const handleQuickSaveScore = async (taskId: string, rawVal: string) => {
    const trimmed = rawVal.trim();
    const numVal = trimmed === '' ? null : Number(trimmed.replace(',', '.'));
    if (numVal !== null && (isNaN(numVal) || numVal < 1 || numVal > 100)) {
      alert('Masukkan nilai Score antara 1 sampai 100.');
      return;
    }
    const targetTask = allOrganicTasksList.find(t => t.id === taskId);
    const now = new Date();
    const todayIso = `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}-${String(now.getDate()).padStart(2, '0')}`;
    const autoReleaseFinish = numVal === 100
      ? (String(targetTask?.releaseFinish || '').trim() || todayIso)
      : targetTask?.releaseFinish;

    const updateObj: any = { score: numVal };
    if (numVal === 100 && autoReleaseFinish) {
      updateObj.release_finish = autoReleaseFinish;
    }
    const { error } = await supabase.from('job_cards').update(updateObj).eq('id', taskId);
    if (error) {
      const msg = `${error.message || ''} ${(error as any).details || ''}`.toLowerCase();
      if (msg.includes('release_finish')) {
        delete updateObj.release_finish;
        const retry = await supabase.from('job_cards').update(updateObj).eq('id', taskId);
        if (retry.error) {
          const { error: fallbackErr } = await supabase
            .from('job_cards')
            .update({ release: numVal !== null ? `SCORE:${numVal}` : '' })
            .eq('id', taskId);
          if (fallbackErr) {
            alert('Gagal menyimpan Score ke database: ' + fallbackErr.message);
            return;
          }
        }
      } else {
        const { error: fallbackErr } = await supabase
          .from('job_cards')
          .update({ release: numVal !== null ? `SCORE:${numVal}` : '' })
          .eq('id', taskId);
        if (fallbackErr) {
          alert('Gagal menyimpan Score ke database: ' + fallbackErr.message);
          return;
        }
      }
    }
    if (numVal === 100 && autoReleaseFinish) {
      saveLocalReleaseFinish(taskId, autoReleaseFinish);
    }
    setManualTasks(prev => {
      const next = { ...prev };
      Object.keys(next).forEach(k => {
        next[k] = next[k].map(t => t.id === taskId ? { ...t, score: numVal, ...(numVal === 100 && autoReleaseFinish ? { releaseFinish: autoReleaseFinish } : {}) } : t);
      });
      return next;
    });
    setEditingScoreId(null);
    setEditingScoreVal('');
  };

  const handleQuickSaveReleaseFinish = async (taskId: string, newVal: string) => {
    const trimmed = newVal.trim();
    const { error } = await supabase.from('job_cards').update({ release_finish: trimmed }).eq('id', taskId);
    if (error) {
      const msg = `${error.message || ''} ${(error as any).details || ''}`.toLowerCase();
      if (!msg.includes('release_finish')) {
        alert('Gagal menyimpan Release Finish: ' + error.message);
        return;
      }
    }
    saveLocalReleaseFinish(taskId, trimmed);
    setManualTasks(prev => {
      const next = { ...prev };
      Object.keys(next).forEach(k => {
        next[k] = next[k].map(t => t.id === taskId ? { ...t, releaseFinish: trimmed } : t);
      });
      return next;
    });
    setEditingReleaseFinishId(null);
    setEditingReleaseFinishVal('');
  };

  const applyExcludeStatus = async (taskId: string, excluded: boolean, comment: string, holdScore: number | null) => {
    const cleanComment = excluded ? comment.trim() : '';
    const cleanHoldScore = excluded ? holdScore : null;
    const payload: any = { is_excluded: excluded, exclude_comment: cleanComment, hold_score: cleanHoldScore };
    let { error } = await supabase.from('job_cards').update(payload).eq('id', taskId);
    if (error) {
      const msg = `${error.message || ''} ${(error as any).details || ''}`.toLowerCase();
      if (msg.includes('hold_score')) {
        delete payload.hold_score;
        const retry = await supabase.from('job_cards').update(payload).eq('id', taskId);
        error = retry.error;
      }
      const msg2 = error ? `${error.message || ''} ${(error as any).details || ''}`.toLowerCase() : '';
      if (error && !msg2.includes('is_excluded') && !msg2.includes('exclude_comment') && !msg2.includes('hold_score')) {
        alert('Gagal menyimpan status Hold: ' + error.message);
        return false;
      }
    }
    saveLocalExclude(taskId, excluded, cleanComment, cleanHoldScore);
    setManualTasks(prev => {
      const next = { ...prev };
      Object.keys(next).forEach(k => {
        next[k] = next[k].map(t => t.id === taskId ? { ...t, isExcluded: excluded, excludeComment: cleanComment, holdScore: cleanHoldScore } : t);
      });
      return next;
    });
    return true;
  };

  const handleToggleExcludeClick = async (task: TaskItem) => {
    if (task.isExcluded) {
      await applyExcludeStatus(task.id, false, '', null);
    } else {
      setExcludingTask(task);
      setExcludeScoreInput(typeof task.holdScore === 'number' && !isNaN(task.holdScore) ? String(task.holdScore) : '');
      setExcludeCommentInput(task.excludeComment || '');
    }
  };

  const handleConfirmExclude = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!excludingTask) return;
    const numScore = Number(excludeScoreInput.trim().replace(',', '.'));
    if (excludeScoreInput.trim() === '' || isNaN(numScore) || numScore < 1 || numScore > 99) {
      alert('Masukkan nilai Score / Progress antara 1 sampai 99.');
      return;
    }
    const ok = await applyExcludeStatus(excludingTask.id, true, excludeCommentInput, numScore);
    if (ok) {
      setExcludingTask(null);
      setExcludeCommentInput('');
      setExcludeScoreInput('');
    }
  };
  
  // Memastikan data Kadep muncul saat diklik
  const currentBiroMembers = useMemo(() => {
    if (!selectedFormBiro) return [];
    if (selectedFormBiro.biroName.startsWith('Kepala ')) {
      return getKadepForDept(allParsedFromExcel, selectedFormBiro.deptName);
    }
    return getBiroMembers(selectedFormBiro.biroName);
  }, [selectedFormBiro, allParsedFromExcel, getBiroMembers]);
  const [customSubconNames, setCustomSubconNames] = useState<string[]>(() => {
    try {
      return JSON.parse(localStorage.getItem('custom_subcon_members_v1') || '[]');
    } catch { return []; }
  });

  const activeSubconMembers = useMemo(() => {
    if (!subconSelectedBiro) return [];
    const members = [...getSubconMembersForBiro(subconSelectedBiro)];
    customSubconNames.forEach(name => {
      const cleanN = cleanText(name);
      if (cleanN && !members.some(m => cleanText(m.nama) === cleanN)) {
        members.push({
          nama: name,
          nip: '-',
          status: 'Outsourcing',
          jabatan: 'Drafter IV',
          biro: subconSelectedBiro,
          dept: subconSelectedDept?.name || '',
        });
      }
    });
    return members;
  }, [subconSelectedBiro, getSubconMembersForBiro, customSubconNames, subconSelectedDept]);

  const subconWorkOrders = useMemo(() => {
    if (!subconSelectedBiro) return [];
    const prefix = getBiroPrefix(subconSelectedBiro);
    const subconNames = getSubconMembersForBiro(subconSelectedBiro).map(m => cleanText(m.nama));
    const filteredTasks = currentActiveBiroTasks.filter(t =>
      subconNames.includes(cleanText(t.pic)) || SUBCON_WO_PREFIX_RE.test(String(t.kodeJc || '').trim())
    );
    return filteredTasks.map((task, idx) => ({ ...task, packageTitle: task.kodeJc || `${prefix}${idx + 1}` }));
  }, [subconSelectedBiro, currentActiveBiroTasks, getSubconMembersForBiro]);

  // Load Timesheet Outsourcing (status Submitted / Approved) untuk approval Kabiro
  const loadSubconTimesheets = useCallback(async () => {
    setIsLoadingSubconTimesheets(true);
    try {
      const { data: tsList, error: tsErr } = await supabase
        .from('outsourcing_timesheets')
        .select('*')
        .neq('status', 'Draft')
        .order('created_at', { ascending: false });
      if (tsErr) throw tsErr;
      const rows = tsList || [];
      if (rows.length === 0) {
        setSubconTimesheets([]);
        return;
      }
      const ids = rows.map((r: any) => r.id);
      const { data: lineList, error: lineErr } = await supabase
        .from('outsourcing_timesheet_lines')
        .select('*')
        .in('timesheet_id', ids)
        .order('date', { ascending: true });
      if (lineErr) throw lineErr;
      const linesByTs = new Map<string, any[]>();
      (lineList || []).forEach((ln: any) => {
        const key = String(ln.timesheet_id || '');
        if (!linesByTs.has(key)) linesByTs.set(key, []);
        linesByTs.get(key)!.push({
          ...ln,
          effective_hours: Number(ln.effective_hours) || 0,
          overtime_hours: Number(ln.overtime_hours) || 0,
        });
      });
      setSubconTimesheets(rows.map((r: any) => ({
        id: r.id,
        code: r.code || '-',
        user_id: r.user_id || '',
        user_name: r.user_name || '',
        date_start: r.date_start || '',
        date_end: r.date_end || '',
        unit_kerja: r.unit_kerja || '',
        divisi: r.divisi || '',
        status: r.status || 'Submitted',
        created_at: r.created_at,
        lines: linesByTs.get(String(r.id)) || [],
      })));
    } catch (err) {
      console.error('Gagal memuat timesheet outsourcing:', err);
    } finally {
      setIsLoadingSubconTimesheets(false);
    }
  }, []);

  useEffect(() => {
    if (accessMode === 'subkon') {
      loadSubconTimesheets();
    }
  }, [accessMode, loadSubconTimesheets]);

  // Filter timesheet outsourcing yang terkait dengan biro aktif:
  // 1) Mengacu ke Work Order (kode_jc) milik biro ini, ATAU
  // 2) unit_kerja cocok dengan biro ini, ATAU
  // 3) nama personel outsourcing terdaftar di biro ini.
  const biroSubconTimesheets = useMemo(() => {
    if (!subconSelectedBiro) return [];
    const woCodes = new Set(
      subconWorkOrders
        .map(w => cleanText(w.kodeJc || ''))
        .filter(Boolean)
    );
    const subconNames = new Set(
      activeSubconMembers
        .map(m => cleanText(m.nama || ''))
        .filter(Boolean)
    );
    return subconTimesheets.filter(ts => {
      const hasMatchingWo = ts.lines.some(ln => {
        const c = cleanText(ln.work_order_code || '');
        return c !== '' && woCodes.has(c);
      });
      if (hasMatchingWo) return true;
      if (isBiroMatch(ts.unit_kerja || '', subconSelectedBiro)) return true;
      if (subconNames.has(cleanText(ts.user_name || ''))) return true;
      return false;
    });
  }, [subconSelectedBiro, subconWorkOrders, activeSubconMembers, subconTimesheets]);

  const pendingSubconApprovalCount = useMemo(
    () => biroSubconTimesheets.filter(ts => ts.status === 'Submitted').length,
    [biroSubconTimesheets]
  );

  const approvedSubconCount = useMemo(
    () => biroSubconTimesheets.filter(ts => ts.status === 'Approved').length,
    [biroSubconTimesheets]
  );

  const filteredSubconTimesheets = useMemo(() => {
    if (timesheetStatusFilter === 'all') return biroSubconTimesheets;
    return biroSubconTimesheets.filter(ts => ts.status === timesheetStatusFilter);
  }, [biroSubconTimesheets, timesheetStatusFilter]);

  const handleApproveTimesheet = async (ts: { id: string; code: string; user_name: string }) => {
    if (!confirm(`Approve timesheet ${ts.code} milik ${ts.user_name}?`)) return;
    setUpdatingTimesheetId(ts.id);
    try {
      const { error } = await supabase
        .from('outsourcing_timesheets')
        .update({ status: 'Approved' })
        .eq('id', ts.id);
      if (error) throw error;
      setSubconTimesheets(prev => prev.map(item => item.id === ts.id ? { ...item, status: 'Approved' } : item));
      alert(`Timesheet ${ts.code} berhasil di-Approve!`);
    } catch (err: any) {
      alert('Gagal approve timesheet: ' + (err?.message || 'Error'));
    } finally {
      setUpdatingTimesheetId(null);
    }
  };

  const handleReturnTimesheetToDraft = async (ts: { id: string; code: string; user_name: string }) => {
    if (!confirm(`Kembalikan timesheet ${ts.code} milik ${ts.user_name} ke status Draft agar dapat direvisi oleh outsourcing?`)) return;
    setUpdatingTimesheetId(ts.id);
    try {
      const { error } = await supabase
        .from('outsourcing_timesheets')
        .update({ status: 'Draft' })
        .eq('id', ts.id);
      if (error) throw error;
      setSubconTimesheets(prev => prev.filter(item => item.id !== ts.id));
      alert(`Timesheet ${ts.code} dikembalikan ke status Draft.`);
    } catch (err: any) {
      alert('Gagal mengembalikan timesheet: ' + (err?.message || 'Error'));
    } finally {
      setUpdatingTimesheetId(null);
    }
  };

  const organicBiroTasks = useMemo(() => {
    if (!selectedFormBiro?.biroName) return [];
    return currentActiveBiroTasks.filter(t => 
      currentBiroMembers.some(m => cleanText(m.nama) === cleanText(t.pic)) &&
      (!t.kodeJc || t.kodeJc.trim() === '')
    );
  }, [currentActiveBiroTasks, currentBiroMembers, selectedFormBiro]);

  // Pilihan Kode Proyek di Form: nama proyek tanpa tulisan "Drawing Control"
  const projectOptions = useMemo((): string[] => {
    return getFormDriveProjectOptions().map(p =>
      p.replace(/^drawing\s+control\s+/i, '').replace(/\.xlsx?$/i, '').trim()
    );
  }, []);

  const dynamicTaskOptions = useMemo((): string[] => {
    const cleanProj = cleanText(formData.kodeProyek || '');
    const rowsForThisProj = drawingControlMap[cleanProj] || [];
    const taskMap = new Map<string, string>();
    rowsForThisProj.forEach(r => {
      if (r.fullDeskripsi) {
        const norm = cleanText(r.fullDeskripsi);
        if (!taskMap.has(norm)) taskMap.set(norm, r.fullDeskripsi);
      }
    });
    customDescriptions.forEach(desc => {
      const cleaned = desc.trim();
      const norm = cleanText(cleaned);
      if (cleaned && norm && !taskMap.has(norm)) taskMap.set(norm, cleaned);
    });
    Object.values(manualTasks).forEach(tasks => {
      tasks.forEach(t => {
        const cleaned = (t.taskName || '').trim();
        const norm = cleanText(cleaned);
        if (cleaned && norm && !taskMap.has(norm)) taskMap.set(norm, cleaned);
      });
    });
    if (jobcardWorkbook) {
      try {
        jobcardWorkbook.SheetNames.forEach(sheetName => {
          const sheet = jobcardWorkbook.Sheets[sheetName]; if (!sheet) return;
          const rows: any[][] = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });
          let taskCol = 3;
          for (let r = 0; r < Math.min(5, rows.length); r++) {
            const rowVals = (rows[r] || []).map(v => String(v).trim().toLowerCase());
            const foundIdx = rowVals.findIndex(v => v.includes('task') || v.includes('deskripsi') || v.includes('uraian') || v.includes('pekerjaan'));
            if (foundIdx !== -1) { taskCol = foundIdx; break; }
          }
          rows.forEach((row, idx) => {
            if (idx < 1 || !row) return;
            const raw = String(row[taskCol] || '').replace(/[\u00A0\u200B\uFEFF\t\r\n\s]+/g, ' ').trim();
            if (!raw || raw.toLowerCase() === 'nan' || raw.toLowerCase().includes('desc pekerjaan') || raw.toLowerCase() === 'deskripsi') return;
            const cleaned = raw.replace(/[\.,;:\-_/\\\s]+$/, '').trim();
            const normKey = cleanText(cleaned);
            if (cleaned && normKey && !taskMap.has(normKey)) taskMap.set(normKey, cleaned);
          });
        });
      } catch {}
    }
    return Array.from(taskMap.values()).sort((a, b) => a.localeCompare(b));
  }, [formData.kodeProyek, drawingControlMap, jobcardWorkbook, customDescriptions, manualTasks]);

  // Pilihan Drawing Number & Drawing Name di Form: diambil dari tab Drawing Control proyek kapal terpilih + tambahan custom jika tidak ditemukan saat dicari
  const buildDrawingNumberAndNameOptions = useCallback((projectCode: string) => {
    const cleanProj = cleanText(projectCode || '');
    const rowsForProj = drawingControlMap[cleanProj] || [];
    const numMap = new Map<string, SelectOption>();
    const nameMap = new Map<string, SelectOption>();

    rowsForProj.forEach(r => {
      const no = (r.noDwg || '').trim();
      const nm = (r.drawingName || '').trim();
      if (no) {
        const k = cleanText(no);
        if (k && !numMap.has(k)) {
          numMap.set(k, { value: no, label: no });
        }
      }
      if (nm) {
        const k = cleanText(nm);
        if (k && !nameMap.has(k)) {
          nameMap.set(k, { value: nm, label: nm });
        }
      }
    });

    customDrawingNumbers.forEach(no => {
      const trimmed = (no || '').trim();
      const k = cleanText(trimmed);
      if (trimmed && k && !numMap.has(k)) {
        numMap.set(k, { value: trimmed, label: trimmed });
      }
    });

    customDrawingNames.forEach(nm => {
      const trimmed = (nm || '').trim();
      const k = cleanText(trimmed);
      if (trimmed && k && !nameMap.has(k)) {
        nameMap.set(k, { value: trimmed, label: trimmed });
      }
    });

    return {
      numberOptions: Array.from(numMap.values()),
      nameOptions: Array.from(nameMap.values()),
    };
  }, [drawingControlMap, customDrawingNumbers, customDrawingNames]);

  const formDrawingOpts = useMemo(
    () => buildDrawingNumberAndNameOptions(formData.kodeProyek),
    [buildDrawingNumberAndNameOptions, formData.kodeProyek]
  );
  const editDrawingOpts = useMemo(
    () => buildDrawingNumberAndNameOptions(editFormData.project),
    [buildDrawingNumberAndNameOptions, editFormData.project]
  );

  // Info Plan dari Drawing Control untuk gambar yang sedang dipilih di Form & Modal Edit.
  // Kolom Drawing Name / Plan JO hanya dikunci jika nilainya memang tersedia di Drawing Control (bila kosong di sheet, tetap bisa diisi manual).
  const formDrawingPlanInfo = useMemo(() => {
    if (!formData.drawingNumber || !formData.drawingNumber.trim()) {
      return { planStart: '', planFinish: '', jo: '', rev: '0' } as ReturnType<typeof findDrawingPlanInfo>;
    }
    const cleanProj = cleanText(formData.kodeProyek || '');
    const rows = drawingControlMap[cleanProj] || [];
    const cNo = cleanText(formData.drawingNumber);
    if (!rows.some(r => cleanText(r.noDwg) === cNo)) {
      return { planStart: '', planFinish: '', jo: '', rev: '0' } as ReturnType<typeof findDrawingPlanInfo>;
    }
    return findDrawingPlanInfo(rows, formData.drawingNumber, formData.drawingName, formData.rev);
  }, [formData.drawingNumber, formData.drawingName, formData.rev, formData.kodeProyek, drawingControlMap]);

  const isDrawingNumberExisting = Boolean(formDrawingPlanInfo.row);
  const isDrawingNameLocked = isDrawingNumberExisting && Boolean(formDrawingPlanInfo.row?.drawingName);
  const isDrawingJoLocked = isDrawingNumberExisting && Boolean(formDrawingPlanInfo.jo);

  const editDrawingPlanInfo = useMemo(() => {
    if (!editFormData.drawingNumber || !editFormData.drawingNumber.trim()) {
      return { planStart: '', planFinish: '', jo: '', rev: '0' } as ReturnType<typeof findDrawingPlanInfo>;
    }
    const cleanProj = cleanText(editFormData.project || '');
    const rows = drawingControlMap[cleanProj] || [];
    const cNo = cleanText(editFormData.drawingNumber);
    if (!rows.some(r => cleanText(r.noDwg) === cNo)) {
      return { planStart: '', planFinish: '', jo: '', rev: '0' } as ReturnType<typeof findDrawingPlanInfo>;
    }
    return findDrawingPlanInfo(rows, editFormData.drawingNumber, editFormData.drawingName, editFormData.rev);
  }, [editFormData.drawingNumber, editFormData.drawingName, editFormData.rev, editFormData.project, drawingControlMap]);

  const isEditDrawingNumberExisting = Boolean(editDrawingPlanInfo.row);
  const isEditDrawingNameLocked = isEditDrawingNumberExisting && Boolean(editDrawingPlanInfo.row?.drawingName);
  const isEditDrawingJoLocked = isEditDrawingNumberExisting && Boolean(editDrawingPlanInfo.jo);

  // Halaman Dashboard KPI Individual (dibuka dari tombol di portal Organik)
  if (showKpi) {
    return (
      <React.Suspense fallback={<div className="min-h-screen bg-slate-950 text-slate-300 flex items-center justify-center text-sm">Memuat Dashboard KPI...</div>}>
        <KpiDashboardPage user={user} onLogout={onLogout} onBack={() => { setShowKpi(false); loadAllJobCards(); }} />
      </React.Suspense>
    );
  }

  return (
    <div className="bg-slate-950 text-slate-100 min-h-screen font-sans">
      {/* Header */}
      <header className="kabiro-header sticky top-0 z-30 bg-slate-900/95 backdrop-blur border-b border-slate-800">
        <div className="max-w-6xl mx-auto px-4 h-14 flex items-center justify-between gap-3">
          <div className="flex items-center gap-2.5 cursor-pointer" onClick={() => { setAccessMode('landing'); setSelectedDept(null); setSelectedFormBiro(null); setSubconSelectedBiro(null); setSubconSelectedDept(null); }}>
            <div className="p-1.5 bg-blue-600/15 border border-blue-500/30 rounded-md text-blue-400">
              <Building2 className="w-4 h-4" />
            </div>
            <div className="flex items-center gap-2">
              <span className="font-bold text-sm text-white tracking-tight">DIVISI DESAIN</span>
              <span className="text-slate-700">|</span>
              <span className="text-xs font-medium text-slate-300">Kepala Biro</span>
              {accessMode !== 'landing' && (
                <span className="text-[11px] px-2 py-0.5 rounded font-medium bg-slate-800 text-slate-300 border border-slate-700">
                  {accessMode === 'organik' ? 'Pegawai Organik' : 'Mitra / Subkon'}
                </span>
              )}
            </div>
          </div>
          <div className="flex items-center gap-2">
            <span className="hidden md:inline text-xs text-slate-400 mr-1">{user.nama}</span>
            {accessMode !== 'landing' && (
              <button onClick={() => { setAccessMode('landing'); setSelectedDept(null); setSelectedFormBiro(null); setSubconSelectedBiro(null); setSubconSelectedDept(null); }}
                className="px-3 py-1.5 text-xs bg-slate-800 hover:bg-slate-700 text-slate-200 rounded-md border border-slate-700 cursor-pointer transition">
                Ganti Portal
              </button>
            )}
            <button onClick={onLogout} className="px-3 py-1.5 text-xs bg-slate-800 hover:bg-rose-600/20 text-slate-300 hover:text-rose-300 rounded-md border border-slate-700 hover:border-rose-500/30 cursor-pointer transition">
              Keluar
            </button>
          </div>
        </div>
      </header>

      <main className="w-full px-6 py-6">
        {/* ================= 1. LANDING PAGE ================= */}
        {accessMode === 'landing' && (
          <div className="max-w-3xl mx-auto py-8 sm:py-14 space-y-8">
            <div className="text-center space-y-2.5">
              <div className="inline-flex items-center gap-2 px-3 py-1 rounded-full bg-blue-500/10 border border-blue-500/20 text-blue-400 text-xs font-semibold">
                <Building2 className="w-3.5 h-3.5" />
                <span>Portal Kepala Biro</span>
              </div>
              <h1 className="text-2xl sm:text-3xl font-extrabold text-white tracking-tight">
                Pilih Portal Penugasan
              </h1>
              <p className="text-sm text-slate-400 max-w-md mx-auto">
                Selamat datang, <span className="font-semibold text-slate-200">{user.nama}</span>.
              </p>
              {detectedKabiroInfo && (
                <div className="inline-flex items-center gap-2 px-3.5 py-1.5 rounded-xl bg-slate-900 border border-slate-800 text-xs font-medium text-blue-400">
                  <span>{detectedKabiroInfo.biroName}</span>
                  <span className="text-slate-400">•</span>
                  <span className="text-slate-400">{detectedKabiroInfo.deptName}</span>
                </div>
              )}
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-2 gap-6">
              <div
                onClick={() => {
                  setAccessMode('organik');
                  setSelectedDept(null);
                  setSelectedFormBiro(null);
                }}
                className="bg-slate-900 border border-slate-800 hover:border-blue-500 rounded-2xl overflow-hidden cursor-pointer text-left transition-all duration-200 hover:-translate-y-1 hover:shadow-xl group flex flex-col justify-between kabiro-portal-card"
              >
                <div className="h-1.5 w-full bg-gradient-to-r from-blue-500 via-indigo-500 to-sky-400" />
                <div className="p-6 flex-1 flex flex-col justify-between space-y-6">
                  <div className="space-y-4">
                    <div className="flex items-start justify-between gap-3">
                      <div className="w-14 h-14 rounded-2xl bg-blue-500/10 border border-blue-500/20 text-blue-400 flex items-center justify-center group-hover:scale-105 transition-transform">
                        <Briefcase className="w-7 h-7" />
                      </div>
                      <span className="px-2.5 py-1 rounded-full text-[11px] font-bold bg-blue-500/10 text-blue-400 border border-blue-500/20">
                        PKWTT &amp; PKWT
                      </span>
                    </div>
                    <div className="space-y-1.5">
                      <h3 className="text-lg font-extrabold text-white group-hover:text-blue-400 transition-colors">
                        Pegawai Organik
                      </h3>
                      <p className="text-xs text-slate-400 leading-relaxed">
                        Kelola input form penugasan, daftar anggota, rekap absensi biro &amp; Kadep, serta dashboard KPI.
                      </p>
                      {detectedKabiroInfo && (
                        <p className="text-[11px] text-blue-400 font-mono pt-1">
                          Otorisasi: {detectedKabiroInfo.biroName}
                        </p>
                      )}
                    </div>
                  </div>
                  <div className="pt-4 border-t border-slate-800 flex items-center justify-between text-xs font-bold text-blue-400">
                    <span>Masuk Portal Organik</span>
                    <span className="w-7 h-7 rounded-full bg-blue-500/10 flex items-center justify-center group-hover:bg-blue-600 group-hover:text-white transition">
                      <ChevronRight className="w-4 h-4 group-hover:translate-x-0.5 transition-transform" />
                    </span>
                  </div>
                </div>
              </div>

              <div
                onClick={() => {
                  setAccessMode('subkon');
                  setSubconSelectedDept(null);
                  setSubconSelectedBiro(null);
                }}
                className="bg-slate-900 border border-slate-800 hover:border-amber-500 rounded-2xl overflow-hidden cursor-pointer text-left transition-all duration-200 hover:-translate-y-1 hover:shadow-xl group flex flex-col justify-between kabiro-portal-card"
              >
                <div className="h-1.5 w-full bg-gradient-to-r from-amber-500 via-orange-500 to-yellow-400" />
                <div className="p-6 flex-1 flex flex-col justify-between space-y-6">
                  <div className="space-y-4">
                    <div className="flex items-start justify-between gap-3">
                      <div className="w-14 h-14 rounded-2xl bg-amber-500/10 border border-amber-500/20 text-amber-400 flex items-center justify-center group-hover:scale-105 transition-transform">
                        <HardHat className="w-7 h-7" />
                      </div>
                      <span className="px-2.5 py-1 rounded-full text-[11px] font-bold bg-amber-500/10 text-amber-400 border border-amber-500/20">
                        Outsourcing
                      </span>
                    </div>
                    <div className="space-y-1.5">
                      <h3 className="text-lg font-extrabold text-white group-hover:text-amber-400 transition-colors">
                        Mitra / Subkon
                      </h3>
                      <p className="text-xs text-slate-400 leading-relaxed">
                        Kelola Work Order (WO), penugasan drafter mitra, serta pemantauan progres pekerjaan outsourcing.
                      </p>
                      {detectedKabiroInfo && (
                        <p className="text-[11px] text-amber-400 font-mono pt-1">
                          Otorisasi: {detectedKabiroInfo.biroName}
                        </p>
                      )}
                    </div>
                  </div>
                  <div className="pt-4 border-t border-slate-800 flex items-center justify-between text-xs font-bold text-amber-400">
                    <span>Masuk Portal Subkon</span>
                    <span className="w-7 h-7 rounded-full bg-amber-500/10 flex items-center justify-center group-hover:bg-amber-600 group-hover:text-white transition">
                      <ChevronRight className="w-4 h-4 group-hover:translate-x-0.5 transition-transform" />
                    </span>
                  </div>
                </div>
              </div>
            </div>
          </div>
        )}

        {/* ================= 2. PORTAL SUBKON ================= */}
        {accessMode === 'subkon' && !subconSelectedDept && !subconSelectedBiro && (
          <div className="space-y-5">
            <div className="flex items-center justify-between border-b border-slate-800 pb-3 flex-wrap gap-2">
              <div>
                <h2 className="text-lg font-bold text-white">Pilih Departemen</h2>
                <span className="text-xs text-slate-400">Total {dynamicOutsourcingList.length} Personel Outsourcing</span>
              </div>
              <div className="flex items-center gap-2 flex-wrap">
                {/* TOMBOL UPLOAD DIHAPUS UNTUK KABIRO */}
                <input
                  type="text"
                  placeholder="Cari..."
                  value={subconSearch}
                  onChange={(e) => setSubconSearch(e.target.value)}
                  className="px-3 py-1.5 bg-slate-800 border border-slate-700 rounded-lg text-xs text-white focus:outline-none w-44"
                />
              </div>
            </div>
            <div className="grid grid-cols-1 sm:grid-cols-2 md:grid-cols-3 gap-3">
              {filteredSubconDepartments.map((dept) => {
                const count = getSubconCountForDept(dept.name);
                return (
                  <div key={dept.id} onClick={() => setSubconSelectedDept(dept)}
                    className="bg-slate-900 border border-slate-800 hover:border-amber-500/60 rounded-xl p-4 cursor-pointer transition flex items-center justify-between">
                    <div>
                      <h4 className="font-semibold text-white text-sm">{dept.name}</h4>
                      <span className="text-xs text-slate-400">{dept.biros.length} Biro</span>
                    </div>
                    <span className="px-2 py-0.5 bg-amber-500/10 text-amber-400 border border-amber-500/20 rounded font-bold text-xs">{count}</span>
                  </div>
                );
              })}
            </div>
          </div>
        )}

        {accessMode === 'subkon' && subconSelectedDept && !subconSelectedBiro && (
          <div className="space-y-4">
            <button onClick={() => setSubconSelectedDept(null)} className="px-3 py-1 text-xs bg-slate-800 hover:bg-slate-700 rounded border border-slate-700 flex items-center gap-1 cursor-pointer">
              <ArrowLeft className="w-3.5 h-3.5" /> Kembali
            </button>
            <div className="border-b border-slate-800 pb-2">
              <h2 className="text-base font-bold text-white">{subconSelectedDept.name}</h2>
              <span className="text-xs text-slate-400">Pilih biro penugasan</span>
            </div>
            <div className="space-y-2">
              {subconSelectedDept.biros.map((biro) => {
                const countInBiro = getSubconMembersForBiro(biro.name).length;
                const allowed = isMyBiro(biro.name);
                return (
                  <div key={biro.id} className={`bg-slate-900 border rounded-xl p-3.5 flex flex-col sm:flex-row sm:items-center justify-between gap-3 transition ${
                    allowed ? 'border-slate-800 hover:border-amber-500/50' : 'border-slate-800/60 opacity-60 bg-slate-950/40'
                  }`}>
                    <div className="flex items-center gap-2 flex-wrap">
                      <span className={`font-semibold text-sm ${allowed ? 'text-white' : 'text-slate-400'}`}>{biro.name}</span>
                      <span className="text-xs text-amber-400 font-mono">({countInBiro} Org)</span>
                      {allowed ? (
                        <span className="px-2 py-0.5 rounded text-[10px] font-bold bg-amber-500/15 text-amber-400 border border-amber-500/30">Biro Anda</span>
                      ) : (
                        <span className="px-2 py-0.5 rounded text-[10px] font-mono text-slate-500 bg-slate-900 border border-slate-800 flex items-center gap-1">
                          <Lock className="w-2.5 h-2.5 text-slate-500" /> Terkunci
                        </span>
                      )}
                    </div>
                    <div className="flex items-center gap-1.5 self-end sm:self-auto flex-wrap">
                      {allowed ? (
                        <>
                          <button onClick={() => { setSubconSelectedBiro(biro.name); setSubconPageMode('members'); }}
                            className="px-2.5 py-1 bg-slate-800 hover:bg-slate-700 text-xs rounded border border-slate-700 cursor-pointer transition">Anggota</button>
                          <button onClick={() => { setSubconSelectedBiro(biro.name); setSubconPageMode('form'); }}
                            className="px-2.5 py-1 bg-emerald-600 hover:bg-emerald-500 text-white font-semibold text-xs rounded cursor-pointer transition">Form</button>
                          <button onClick={() => { setSubconSelectedBiro(biro.name); setSubconPageMode('release'); }}
                            className="px-2.5 py-1 bg-purple-600 hover:bg-purple-500 text-white font-semibold text-xs rounded cursor-pointer transition">Work Order</button>
                          <button onClick={() => { setSubconSelectedBiro(biro.name); setSubconPageMode('approval'); loadSubconTimesheets(); }}
                            className="px-2.5 py-1 bg-cyan-600 hover:bg-cyan-500 text-white font-semibold text-xs rounded cursor-pointer transition">Approval Timesheet</button>
                        </>
                      ) : (
                        <span className="text-[11px] text-slate-500 italic py-1 px-2">Tidak memiliki akses</span>
                      )}
                    </div>
                  </div>
                );
              })}
            </div>
          </div>
        )}

        {accessMode === 'subkon' && subconSelectedBiro && (
          <div className="space-y-4">
            <button onClick={() => setSubconSelectedBiro(null)} className="px-3 py-1 text-xs bg-slate-800 hover:bg-slate-700 rounded border border-slate-700 flex items-center gap-1 cursor-pointer">
              <ArrowLeft className="w-3.5 h-3.5" /> Kembali
            </button>
            <div className="bg-slate-900 border border-slate-800 rounded-xl p-3.5 flex flex-col sm:flex-row sm:items-center justify-between gap-3">
              <div>
                <h3 className="font-bold text-white text-base">{subconSelectedBiro}</h3>
                <span className="text-xs text-slate-400 font-mono">{activeSubconMembers.length} Personel Outsourcing • Kode Biro: <b className="text-amber-400">{getBiroPrefix(subconSelectedBiro)}</b></span>
              </div>
              <div className="bg-slate-950 p-1 rounded-lg border border-slate-800 flex gap-1 text-xs font-semibold">
                <button onClick={() => setSubconPageMode('members')}
                  className={`px-3 py-1 rounded transition cursor-pointer ${subconPageMode === 'members' ? 'bg-amber-600 text-white font-bold shadow' : 'text-slate-400 hover:text-white hover:bg-slate-900'}`}>Anggota</button>
                <button onClick={() => setSubconPageMode('form')}
                  className={`px-3 py-1 rounded transition cursor-pointer ${subconPageMode === 'form' ? 'bg-emerald-600 text-white font-bold shadow' : 'text-slate-400 hover:text-white hover:bg-slate-900'}`}>Form</button>
                <button onClick={() => setSubconPageMode('release')}
                  className={`px-3 py-1 rounded transition cursor-pointer flex items-center gap-1 ${subconPageMode === 'release' ? 'bg-purple-600 text-white font-bold shadow' : 'text-purple-300 hover:text-white hover:bg-slate-900'}`}>
                  <FileCheck className="w-3 h-3 text-amber-300" /> Work Order ({subconWorkOrders.length})
                </button>
                <button
                  onClick={() => { setSubconPageMode('approval'); loadSubconTimesheets(); }}
                  className={`px-3 py-1 rounded transition cursor-pointer flex items-center gap-1.5 ${subconPageMode === 'approval' ? 'bg-cyan-600 text-white font-bold shadow' : 'text-cyan-300 hover:text-white hover:bg-slate-900'}`}
                >
                  <Check className="w-3 h-3" /> Approval Timesheet
                  {pendingSubconApprovalCount > 0 && (
                    <span className="px-1.5 py-0.5 rounded-full text-[10px] font-bold bg-rose-500 text-white leading-none">
                      {pendingSubconApprovalCount}
                    </span>
                  )}
                </button>
              </div>
            </div>
            
            {subconPageMode === 'members' && (
              <div className="space-y-2.5">
                {activeSubconMembers.length > 0 ? activeSubconMembers.map((person) => {
                  const personTasks = currentActiveBiroTasks.filter(t => cleanText(t.pic) === cleanText(person.nama));
                  const isExpanded = !!expandedCards[person.nama];
                  return (
                    <div key={`${person.nama}-${person.nip}`} className="bg-slate-900 border border-slate-800 rounded-xl overflow-hidden">
                      <div onClick={() => toggleAccordion(person.nama)} className="p-3.5 flex items-center justify-between cursor-pointer hover:bg-slate-800/40 transition">
                        <div className="flex items-center gap-3">
                          <div className="w-8 h-8 rounded-lg bg-amber-500/10 border border-amber-500/20 text-amber-400 flex items-center justify-center font-bold text-xs">{person.nama.charAt(0)}</div>
                          <div>
                            <div className="font-semibold text-white text-sm">{person.nama}</div>
                            <div className="text-xs text-slate-400 font-mono">NIP: {person.nip || '-'} • <span className="text-cyan-400">{person.jabatan}</span></div>
                          </div>
                        </div>
                        <div className="flex items-center gap-3">
                          <span className="text-xs font-mono text-slate-400 hidden sm:inline">{personTasks.length} Tugas</span>
                          <div className={`p-1.5 rounded-lg bg-slate-950 border border-slate-800 text-slate-400 transition-transform duration-200 ${isExpanded ? 'text-amber-400' : ''}`}>
                            {isExpanded ? <ChevronUp className="w-4 h-4" /> : <ChevronDown className="w-4 h-4" />}
                          </div>
                        </div>
                      </div>
                      {isExpanded && (
                        <div className="p-3.5 border-t border-slate-800 bg-slate-950/60">
                          {personTasks.length > 0 ? (
                            <div className="overflow-x-auto">
                              <table className="w-full text-left text-xs">
                                <thead><tr className="text-slate-400 border-b border-slate-800">
                                  <th className="py-2 px-2.5 w-8">#</th>
                                  <th className="py-2 px-2.5 font-mono text-amber-400">Kode WO</th>
                                  <th className="py-2 px-2.5">Proyek</th>
                                  <th className="py-2 px-2.5">Deskripsi</th>
                                  <th className="py-2 px-2.5 font-mono">Jadwal</th>
                                  <th className="py-2 px-2.5 font-mono">JO</th>
                                  <th className="py-2 px-2.5 text-center w-20">Aksi</th>
                                </tr></thead>
                                <tbody className="divide-y divide-slate-800 text-slate-300">
                                  {personTasks.map((task, tIdx) => (
                                    <tr key={task.id} className="hover:bg-slate-900/40">
                                      <td className="py-2 px-2.5 text-slate-500 font-mono">{tIdx + 1}</td>
                                      <td className="py-2 px-2.5 font-mono font-bold text-amber-300">{task.kodeJc || `${getBiroPrefix(subconSelectedBiro)}${tIdx + 1}`}</td>
                                      <td className="py-2 px-2.5 text-emerald-400">{task.project}</td>
                                      <td className="py-2 px-2.5 text-slate-200">{task.taskName}</td>
                                      <td className="py-2 px-2.5 font-mono text-[11px] text-slate-400">{formatDisplayDate(task.startDate)} s/d {formatDisplayDate(task.endDate)}</td>
                                      <td className="py-2 px-2.5 font-mono text-violet-300">{task.jo ? String(task.jo).replace(/^#+/, '') : '-'}</td>
                                      <td className="py-2 px-2.5 text-center">
                                        <div className="flex items-center justify-center gap-1.5">
                                          <button 
                                            onClick={(e) => { e.stopPropagation(); handleOpenEdit(task); }} 
                                            className="p-1 rounded bg-slate-800 hover:bg-blue-500/20 text-slate-400 hover:text-blue-400 transition cursor-pointer"
                                            title="Edit Tugas"
                                          >
                                            <Pencil className="w-3.5 h-3.5" />
                                          </button>
                                          <button 
                                            onClick={(e) => { e.stopPropagation(); handleDeleteTask(task.id); }} 
                                            className="p-1 rounded bg-slate-800 hover:bg-rose-500/20 text-slate-400 hover:text-rose-400 transition cursor-pointer"
                                            title="Hapus Tugas"
                                          >
                                            <Trash2 className="w-3.5 h-3.5" />
                                          </button>
                                        </div>
                                      </td>
                                    </tr>
                                  ))}
                                </tbody>
                              </table>
                            </div>
                          ) : <div className="text-xs text-slate-500 py-3 text-center italic">Belum ada tugas.</div>}
                        </div>
                      )}
                    </div>
                  );
                }) : <div className="py-8 text-center text-xs text-slate-500 bg-slate-900 border border-slate-800 rounded-xl">Tidak ada personel outsourcing di biro ini</div>}
              </div>
            )}

            {subconPageMode === 'form' && (
              <div className="space-y-4">
                <div className="bg-slate-900 border border-slate-800 rounded-xl p-5">
                  <form onSubmit={handleSubmitForm} className="space-y-4 text-xs">
                    {/* 1. Informasi Personel & Proyek */}
                    <div className="bg-slate-950/60 border border-slate-800/80 rounded-xl p-3.5 space-y-3">
                      <div className="text-[11px] font-bold text-white flex items-center gap-1.5 border-b border-slate-800/80 pb-2">
                        <Users className="w-3.5 h-3.5 text-blue-400" />
                        <span>1. Informasi Drafter (Outsourcing) &amp; Proyek</span>
                      </div>
                      <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
                        <div className="md:col-span-2">
                          <label className="block text-slate-400 mb-1">Nama Drafter / Personel (Outsourcing) <span className="text-rose-400">*</span></label>
                          <SearchableSelect
                            options={activeSubconMembers.map((p, idx) => ({
                              value: p.nama,
                              label: `${String(idx + 1).padStart(2, '0')}. ${p.nama} (${p.jabatan || 'Outsourcing'})`,
                            }))}
                            value={formData.nama}
                            onChange={(val) => setFormData(prev => ({ ...prev, nama: val }))}
                            allowCustom
                            customAddLabel="+ Tambah Personel Outsourcing Baru"
                            onAddCustom={(val) => {
                              const trimmed = val.trim();
                              if (trimmed) {
                                setCustomSubconNames(prev => {
                                  const next = Array.from(new Set([...prev, trimmed]));
                                  try { localStorage.setItem('custom_subcon_members_v1', JSON.stringify(next)); } catch {}
                                  return next;
                                });
                                setFormData(prev => ({ ...prev, nama: trimmed }));
                              }
                            }}
                            placeholder="Ketik atau pilih nama personel outsourcing..."
                            required
                          />
                        </div>
                        <div>
                          <label className="block text-slate-400 mb-1">Kode Proyek <span className="text-rose-400">*</span></label>
                          <SearchableSelect options={projectOptions} value={formData.kodeProyek} onChange={(val) => handleProjectChange(val)}
                            placeholder="Ketik kode proyek..." required />
                        </div>
                        <div>
                          <label className="block text-slate-400 mb-1">Type Pekerjaan <span className="text-rose-400">*</span></label>
                          <select
                            value={formData.type || 'Drawing'}
                            onChange={(e) => setFormData(prev => ({ ...prev, type: e.target.value }))}
                            className="w-full px-3 py-2 bg-slate-950 border border-slate-700 rounded-lg text-white focus:outline-none cursor-pointer"
                          >
                            {TASK_TYPE_OPTIONS.map(opt => (
                              <option key={opt} value={opt}>{opt}</option>
                            ))}
                          </select>
                        </div>
                      </div>
                    </div>

                    {/* 2. Detail Gambar, Deskripsi & Plan JO */}
                    <div className="bg-slate-950/60 border border-slate-800/80 rounded-xl p-3.5 space-y-3">
                      <div className="text-[11px] font-bold text-white flex items-center gap-1.5 border-b border-slate-800/80 pb-2">
                        <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-400" />
                        <span>2. Detail Gambar, Deskripsi &amp; Plan JO</span>
                      </div>
                      <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
                        <div className="md:col-span-2">
                          <div className="flex items-center justify-between mb-1">
                            <label className="text-slate-400">Drawing Number</label>
                            {isFetchingDrawing && <span className="text-[10px] text-amber-400 animate-pulse font-mono">Mengambil dari Drive...</span>}
                          </div>
                          <SearchableSelect
                            options={formDrawingOpts.numberOptions}
                            value={formData.drawingNumber}
                            onChange={handleDrawingNumberChange}
                            allowCustom
                            customAddLabel="+ Tambah Drawing Number"
                            onAddCustom={(val) => setCustomDrawingNumbers(addCustomListByKey(CUSTOM_DWG_NO_KEY, val))}
                            placeholder="Ketik / pilih no dwg (misal: E25291.01100)..."
                          />
                        </div>
                        <div className="md:col-span-2">
                          <div className="flex items-center justify-between mb-1">
                            <label className="text-slate-400">Drawing Name</label>
                            {isDrawingNameLocked && <span className="text-[10px] text-amber-400/80 font-mono">Terkunci dari Drawing Control</span>}
                          </div>
                          {isDrawingNameLocked ? (
                            <input
                              type="text"
                              readOnly
                              value={formData.drawingName}
                              title="Otomatis terkunci dari data Drawing Control"
                              className="w-full px-3 py-2 bg-slate-900/60 border border-slate-800 rounded-lg text-slate-400 cursor-not-allowed font-medium"
                            />
                          ) : (
                            <SearchableSelect
                              options={formDrawingOpts.nameOptions}
                              value={formData.drawingName}
                              onChange={handleDrawingNameChange}
                              allowCustom
                              customAddLabel="+ Tambah Drawing Name"
                              onAddCustom={(val) => setCustomDrawingNames(addCustomListByKey(CUSTOM_DWG_NAME_KEY, val))}
                              placeholder="Ketik / pilih nama gambar (misal: Shaft Protection)..."
                              required={!formData.drawingNumber}
                            />
                          )}
                        </div>

                        <div className="md:col-span-2">
                          <div className="flex items-center justify-between mb-1">
                            <label className="text-slate-400">Deskripsi Tugas <span className="text-[10px] text-slate-500 font-normal">(Opsional)</span></label>
                            <span className="text-[10px] text-cyan-400 font-mono">Bisa diedit</span>
                          </div>
                          <input
                            type="text"
                            value={formData.taskName}
                            onChange={(e) => setFormData(prev => ({ ...prev, taskName: e.target.value }))}
                            placeholder="Ketik deskripsi tugas / pekerjaan (opsional)..."
                            className="w-full px-3 py-2 bg-slate-950 border border-slate-700 rounded-lg text-white font-medium text-xs focus:outline-none focus:border-blue-500"
                          />
                        </div>

                        <div>
                          <div className="flex items-center justify-between mb-1">
                            <label className="text-slate-400">Plan JO (Jam Kerja) <span className="text-rose-400">*</span></label>
                            {isDrawingJoLocked && <span className="text-[10px] text-amber-400/80 font-mono">Terkunci dari Drawing Control</span>}
                          </div>
                          <input type="text" inputMode="decimal" value={formData.jo}
                            onChange={(e) => {
                              const newJo = e.target.value.replace(',', '.').replace(/[^0-9.]/g, '');
                              const dcFinish = formDrawingPlanInfo.planFinish;
                              const calcFinish = calculatePlanFinish(formData.startDate, newJo);
                              setFormData(prev => ({
                                ...prev,
                                jo: newJo,
                                endDate: dcFinish ? prev.endDate : (newJo ? (calcFinish || prev.endDate) : ''),
                              }));
                            }}
                            placeholder="Contoh: 24" required
                            readOnly={isDrawingJoLocked}
                            className={`w-full px-3 py-2 rounded-lg font-mono ${
                              isDrawingJoLocked
                                ? 'bg-slate-900/60 border border-slate-800 text-slate-400 cursor-not-allowed'
                                : 'bg-slate-950 border border-slate-700 text-white'
                            }`} />
                        </div>

                        <div>
                          <div className="flex items-center justify-between mb-1">
                            <label className="text-slate-400">Rev (Revisi)</label>
                            {isDrawingNumberExisting && <span className="text-[10px] text-amber-400/80 font-mono">Terkunci dari kolom rev</span>}
                          </div>
                          <input type="text" value={formData.rev}
                            onChange={(e) => {
                              const newRev = e.target.value;
                              const cleanProj = cleanText(formData.kodeProyek || '');
                              const rows = drawingControlMap[cleanProj] || [];
                              let autoRel = '';
                              const exactMatch = rows.find(r => {
                                const cFull = cleanText(r.fullDeskripsi); const cName = cleanText(r.drawingName);
                                const isRevMatch = String(r.rev || '0').trim() === String(newRev).trim();
                                const isNameMatch = cFull === cleanText(formData.taskName) || (cName && cleanText(formData.taskName).includes(cName));
                                return isNameMatch && isRevMatch;
                              });
                              if (exactMatch && exactMatch.finishDate) autoRel = parseToStandardDate(exactMatch.finishDate);
                              else autoRel = '';
                              setFormData(prev => ({ ...prev, rev: newRev, release: autoRel }));
                            }}
                            readOnly={isDrawingNumberExisting}
                            placeholder="0"
                            className={`w-full px-3 py-2 rounded-lg font-mono ${
                              isDrawingNumberExisting
                                ? 'bg-slate-900/60 border border-slate-800 text-slate-400 cursor-not-allowed'
                                : 'bg-slate-950 border border-slate-700 text-white'
                            }`} />
                        </div>
                      </div>
                    </div>

                    {/* 3. Jadwal Pelaksanaan */}
                    <div className="bg-slate-950/60 border border-slate-800/80 rounded-xl p-3.5 space-y-3">
                      <div className="text-[11px] font-bold text-white flex items-center gap-1.5 border-b border-slate-800/80 pb-2">
                        <Clock className="w-3.5 h-3.5 text-cyan-400" />
                        <span>3. Jadwal Pelaksanaan</span>
                      </div>
                      <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
                        <div>
                          <label className="block text-slate-400 mb-1">Plan Start <span className="text-rose-400">*</span></label>
                          <input
                            type="date"
                            value={formData.startDate}
                            onChange={(e) => {
                              const newStart = e.target.value;
                              const dcFinish = formDrawingPlanInfo.planFinish;
                              const calcFinish = calculatePlanFinish(newStart, formData.jo);
                              setFormData(prev => ({
                                ...prev,
                                startDate: newStart,
                                endDate: dcFinish ? prev.endDate : (calcFinish || prev.endDate),
                              }));
                            }}
                            required
                            style={{ colorScheme: 'dark' }}
                            className="w-full px-3 py-2 bg-slate-950 border border-slate-700 rounded-lg text-white focus:outline-none cursor-pointer"
                          />
                        </div>
                        <div>
                          <div className="flex items-center justify-between mb-1">
                            <label className="text-slate-400">Plan Finish <span className="text-rose-400">*</span></label>
                            {formDrawingPlanInfo.planFinish && formData.endDate === formDrawingPlanInfo.planFinish ? (
                              <span className="text-[10px] text-amber-400/80 font-mono">Otomatis dari Drawing Control · Bisa diedit</span>
                            ) : !formDrawingPlanInfo.planFinish && formData.jo && formData.startDate ? (
                              <span className="text-[10px] text-cyan-400 font-mono">Otomatis (Plan JO ÷ 8 jam) · Bisa diedit</span>
                            ) : null}
                          </div>
                          <input type="date" value={formData.endDate} onChange={(e) => setFormData(prev => ({ ...prev, endDate: e.target.value }))}
                            required style={{ colorScheme: 'dark' }}
                            className="w-full px-3 py-2 bg-slate-950 border border-slate-700 rounded-lg text-white focus:outline-none cursor-pointer" />
                        </div>
                      </div>
                    </div>
                    {isSubmittingTask && (
                      <div className="px-3.5 py-2.5 rounded-lg bg-amber-500/10 border border-amber-500/30 text-amber-300 text-xs flex items-center gap-2.5 animate-pulse">
                        <span className="w-4 h-4 border-2 border-amber-400/30 border-t-amber-400 rounded-full animate-spin shrink-0" />
                        <span>Mohon tunggu, sistem sedang memproses dan menerbitkan Work Order...</span>
                      </div>
                    )}
                    <div className="pt-3 border-t border-slate-800 flex justify-end">
                      <button
                        type="submit"
                        disabled={isSubmittingTask}
                        className={`px-5 py-2 text-white font-bold text-xs rounded-lg transition flex items-center gap-2 ${
                          isSubmittingTask
                            ? 'bg-amber-700/70 opacity-80 cursor-wait'
                            : 'bg-amber-600 hover:bg-amber-500 cursor-pointer'
                        }`}
                      >
                        {isSubmittingTask ? (
                          <>
                            <span className="w-3.5 h-3.5 border-2 border-white/30 border-t-white rounded-full animate-spin" />
                            <span>Sedang Memproses Work Order...</span>
                          </>
                        ) : (
                          <span>Simpan Tugas &amp; Terbitkan Work Order</span>
                        )}
                      </button>
                    </div>
                  </form>
                </div>

                {/* Tabel Riwayat (History) Work Order yang Diberikan */}
                <div className="bg-slate-900 border border-slate-800 rounded-xl p-4 space-y-3">
                  <div className="flex items-center justify-between border-b border-slate-800 pb-2.5 flex-wrap gap-2">
                    <div>
                      <h4 className="text-xs font-bold text-white uppercase tracking-wide flex items-center gap-1.5">
                        <Clock className="w-3.5 h-3.5 text-amber-400" />
                        Riwayat (History) Work Order — {subconSelectedBiro}
                      </h4>
                      <p className="text-[11px] text-slate-400">
                        Seluruh Work Order yang pernah diberikan tetap tersimpan di sini ({subconWorkOrders.length} Work Order)
                      </p>
                    </div>
                  </div>
                  {subconWorkOrders.length > 0 ? (
                    <div className="overflow-x-auto">
                      <table className="w-full text-left text-xs">
                        <thead>
                          <tr className="text-slate-400 border-b border-slate-800">
                            <th className="py-2 px-2.5 w-8">#</th>
                            <th className="py-2 px-2.5 font-mono text-amber-400">Kode WO</th>
                            <th className="py-2 px-2.5 font-mono text-violet-300">Nomor JO</th>
                            <th className="py-2 px-2.5">Nama Personel</th>
                            <th className="py-2 px-2.5">Proyek</th>
                            <th className="py-2 px-2.5">Deskripsi</th>
                            <th className="py-2 px-2.5 font-mono">Jadwal</th>
                            <th className="py-2 px-2.5 text-center w-20">Aksi</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-800 text-slate-300">
                          {subconWorkOrders.map((wo, idx) => {
                            const isSelectedPerson = formData.nama && cleanText(wo.pic) === cleanText(formData.nama);
                            return (
                              <tr key={wo.id} className={`hover:bg-slate-800/40 ${isSelectedPerson ? 'bg-amber-500/5' : ''}`}>
                                <td className="py-2 px-2.5 text-slate-500 font-mono">{idx + 1}</td>
                                <td className="py-2 px-2.5 font-mono font-bold text-amber-300">{wo.kodeJc || wo.packageTitle}</td>
                                <td className="py-2 px-2.5 font-mono font-bold text-violet-300">{wo.jo ? String(wo.jo).replace(/^#+/, '') : '-'}</td>
                                <td className="py-2 px-2.5 font-semibold text-white">{wo.pic}</td>
                                <td className="py-2 px-2.5 text-emerald-400 font-mono">{wo.project}</td>
                                <td className="py-2 px-2.5 text-slate-200">{wo.taskName}</td>
                                <td className="py-2 px-2.5 font-mono text-[11px] text-slate-400">{formatDisplayDate(wo.startDate)} s/d {formatDisplayDate(wo.endDate)}</td>
                                <td className="py-2 px-2.5 text-center">
                                  <div className="flex items-center justify-center gap-1.5">
                                    <button
                                      onClick={() => handleOpenEdit(wo)}
                                      className="p-1 rounded bg-slate-800 hover:bg-blue-500/20 text-slate-400 hover:text-blue-400 transition cursor-pointer"
                                      title="Edit Work Order"
                                    >
                                      <Pencil className="w-3.5 h-3.5" />
                                    </button>
                                    <button
                                      onClick={() => handleDeleteTask(wo.id)}
                                      className="p-1 rounded bg-slate-800 hover:bg-rose-500/20 text-slate-400 hover:text-rose-400 transition cursor-pointer"
                                      title="Hapus Work Order"
                                    >
                                      <Trash2 className="w-3.5 h-3.5" />
                                    </button>
                                  </div>
                                </td>
                              </tr>
                            );
                          })}
                        </tbody>
                      </table>
                    </div>
                  ) : (
                    <div className="text-xs text-slate-500 py-4 text-center italic">
                      Belum ada riwayat Work Order di biro ini.
                    </div>
                  )}
                </div>
              </div>
            )}

            {subconPageMode === 'release' && (
              <div className="space-y-3">
                {subconWorkOrders.length > 0 ? (
                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                    {subconWorkOrders.map((pkg) => (
                      <div key={pkg.id} className="bg-slate-900 border border-slate-800 rounded-xl p-4 space-y-2">
                        <div className="flex items-center justify-between border-b border-slate-800 pb-2">
                          <span className="px-2.5 py-0.5 bg-purple-600 rounded text-white font-mono font-bold text-sm tracking-wide shadow-sm">{pkg.packageTitle}</span>
                          <span className="font-mono text-xs text-amber-400 font-bold bg-amber-500/10 px-2 py-0.5 rounded border border-amber-500/20">{pkg.kodeJc || pkg.packageTitle}</span>
                        </div>
                        <div className="text-xs space-y-1">
                          <div className="text-white font-semibold">{pkg.pic}</div>
                          <div className="text-emerald-400 font-mono">{pkg.project} • {pkg.jo}</div>
                          <div className="text-slate-300 text-[11px] bg-slate-950 p-2 rounded border border-slate-800">{pkg.taskName}</div>
                        </div>
                        <div className="text-[10px] text-slate-500 pt-2 border-t border-slate-800 flex justify-between font-mono">
                          <span>{formatDisplayDate(pkg.startDate)} s/d {formatDisplayDate(pkg.endDate)}</span>
                          <button onClick={() => alert(`Mencetak Work Order ${pkg.packageTitle}...`)} className="text-amber-400 hover:underline cursor-pointer flex items-center gap-1">
                            <Printer className="w-3 h-3" /> Cetak
                          </button>
                        </div>
                      </div>
                    ))}
                  </div>
                ) : <div className="bg-slate-900 border border-slate-800 rounded-xl p-8 text-center text-xs text-slate-500">Belum ada Work Order outsourcing di biro ini.</div>}
              </div>
            )}

            {subconPageMode === 'approval' && (
              <div className="space-y-4">
                <div className="bg-slate-900 border border-slate-800 rounded-xl p-4 flex flex-col sm:flex-row sm:items-center justify-between gap-3">
                  <div>
                    <h4 className="text-sm font-bold text-white flex items-center gap-2">
                      <Check className="w-4 h-4 text-cyan-400" />
                      <span>Approval Timesheet Outsourcing</span>
                    </h4>
                    <p className="text-[11px] text-slate-400 mt-0.5">
                      Daftar timesheet yang sudah di-submit oleh mitra outsourcing untuk <b className="text-amber-300">{subconSelectedBiro}</b>.
                    </p>
                  </div>
                  <div className="flex items-center gap-2 flex-wrap">
                    <div className="bg-slate-950 p-1 rounded-lg border border-slate-800 flex gap-1 text-[11px] font-semibold">
                      <button
                        onClick={() => setTimesheetStatusFilter('Submitted')}
                        className={`px-2.5 py-1 rounded cursor-pointer transition ${timesheetStatusFilter === 'Submitted' ? 'bg-blue-600 text-white' : 'text-slate-400 hover:text-white'}`}
                      >
                        Menunggu ({pendingSubconApprovalCount})
                      </button>
                      <button
                        onClick={() => setTimesheetStatusFilter('Approved')}
                        className={`px-2.5 py-1 rounded cursor-pointer transition ${timesheetStatusFilter === 'Approved' ? 'bg-emerald-600 text-white' : 'text-slate-400 hover:text-white'}`}
                      >
                        Approved ({approvedSubconCount})
                      </button>
                      <button
                        onClick={() => setTimesheetStatusFilter('all')}
                        className={`px-2.5 py-1 rounded cursor-pointer transition ${timesheetStatusFilter === 'all' ? 'bg-slate-700 text-white' : 'text-slate-400 hover:text-white'}`}
                      >
                        Semua ({biroSubconTimesheets.length})
                      </button>
                    </div>
                    <button
                      onClick={loadSubconTimesheets}
                      disabled={isLoadingSubconTimesheets}
                      className="px-2.5 py-1.5 bg-slate-800 hover:bg-slate-700 text-slate-200 rounded-lg text-[11px] font-semibold flex items-center gap-1.5 cursor-pointer border border-slate-700 disabled:opacity-50"
                      title="Muat ulang daftar timesheet"
                    >
                      <RefreshCw className={`w-3.5 h-3.5 ${isLoadingSubconTimesheets ? 'animate-spin' : ''}`} />
                      Refresh
                    </button>
                  </div>
                </div>

                {isLoadingSubconTimesheets && biroSubconTimesheets.length === 0 ? (
                  <div className="bg-slate-900 border border-slate-800 rounded-xl p-8 text-center text-xs text-slate-400">
                    Memuat data timesheet outsourcing...
                  </div>
                ) : filteredSubconTimesheets.length === 0 ? (
                  <div className="bg-slate-900 border border-slate-800 rounded-xl p-8 text-center text-xs text-slate-500 italic">
                    {timesheetStatusFilter === 'Submitted'
                      ? 'Tidak ada timesheet outsourcing yang menunggu approval.'
                      : timesheetStatusFilter === 'Approved'
                        ? 'Belum ada timesheet outsourcing yang di-approve.'
                        : 'Belum ada timesheet outsourcing yang disubmit untuk biro ini.'}
                  </div>
                ) : (
                  <div className="space-y-3">
                    {filteredSubconTimesheets.map(ts => {
                      const totalEff = ts.lines.reduce((acc, l) => acc + (Number(l.effective_hours) || 0), 0);
                      const totalOt = ts.lines.reduce((acc, l) => acc + (Number(l.overtime_hours) || 0), 0);
                      const isExpanded = !!expandedTimesheetIds[ts.id];
                      const isBusy = updatingTimesheetId === ts.id;
                      const woSummary = Array.from(new Set(ts.lines.map(l => l.work_order_code).filter(Boolean))).join(', ');
                      return (
                        <div key={ts.id} className="bg-slate-900 border border-slate-800 rounded-xl overflow-hidden">
                          <div className="p-4 flex flex-col md:flex-row md:items-center justify-between gap-3">
                            <div
                              onClick={() => setExpandedTimesheetIds(prev => ({ ...prev, [ts.id]: !prev[ts.id] }))}
                              className="flex-1 cursor-pointer space-y-1.5"
                            >
                              <div className="flex items-center gap-2 flex-wrap">
                                <span className="font-mono font-bold text-sm text-amber-400">{ts.code}</span>
                                <span className={`px-2 py-0.5 rounded-full text-[10px] font-bold border ${
                                  ts.status === 'Approved'
                                    ? 'bg-emerald-500/10 text-emerald-400 border-emerald-500/30'
                                    : 'bg-blue-500/10 text-blue-400 border-blue-500/30'
                                }`}>
                                  {ts.status === 'Submitted' ? 'Menunggu Approval' : ts.status}
                                </span>
                                {woSummary && (
                                  <span className="px-2 py-0.5 rounded text-[10px] font-mono bg-purple-500/10 text-purple-300 border border-purple-500/20">
                                    WO: {woSummary}
                                  </span>
                                )}
                              </div>
                              <div className="text-xs text-white font-semibold">
                                {ts.user_name} <span className="text-slate-400 font-mono font-normal">({ts.user_id})</span>
                              </div>
                              <div className="flex items-center gap-3 flex-wrap text-[11px] text-slate-400 font-mono">
                                <span>Periode: {formatDisplayDate(ts.date_start)} s/d {formatDisplayDate(ts.date_end)}</span>
                                <span>• {ts.lines.length} baris</span>
                                <span className="text-emerald-400">• Efektif: {totalEff.toFixed(2)} jam</span>
                                <span className="text-amber-300">• Lembur: {totalOt.toFixed(2)} jam</span>
                                <span className="text-cyan-300">• Total: {(totalEff + totalOt).toFixed(2)} jam</span>
                              </div>
                            </div>

                            <div className="flex items-center gap-2 shrink-0 flex-wrap">
                              <button
                                type="button"
                                onClick={() => setExpandedTimesheetIds(prev => ({ ...prev, [ts.id]: !prev[ts.id] }))}
                                className="px-2.5 py-1.5 rounded-lg bg-slate-800 hover:bg-slate-700 text-slate-200 text-xs font-semibold flex items-center gap-1 cursor-pointer border border-slate-700"
                              >
                                {isExpanded ? <ChevronUp className="w-3.5 h-3.5" /> : <ChevronDown className="w-3.5 h-3.5" />}
                                Detail
                              </button>
                              {ts.status === 'Submitted' && (
                                <>
                                  <button
                                    type="button"
                                    disabled={isBusy}
                                    onClick={() => handleReturnTimesheetToDraft(ts)}
                                    className="px-3 py-1.5 rounded-lg bg-rose-600/15 hover:bg-rose-600/25 text-rose-300 border border-rose-500/30 text-xs font-semibold cursor-pointer transition disabled:opacity-50"
                                    title="Kembalikan ke Draft agar bisa direvisi outsourcing"
                                  >
                                    Kembalikan
                                  </button>
                                  <button
                                    type="button"
                                    disabled={isBusy}
                                    onClick={() => handleApproveTimesheet(ts)}
                                    className="px-3.5 py-1.5 rounded-lg bg-emerald-600 hover:bg-emerald-500 text-white text-xs font-bold flex items-center gap-1 cursor-pointer shadow transition disabled:opacity-50"
                                  >
                                    <Check className="w-3.5 h-3.5" />
                                    {isBusy ? 'Memproses...' : 'Approve'}
                                  </button>
                                </>
                              )}
                            </div>
                          </div>

                          {isExpanded && (
                            <div className="p-3.5 border-t border-slate-800 bg-slate-950/60 overflow-x-auto">
                              {ts.lines.length === 0 ? (
                                <div className="text-xs text-slate-500 italic py-2 text-center">Tidak ada baris detail timesheet.</div>
                              ) : (
                                <table className="w-full text-left text-xs">
                                  <thead>
                                    <tr className="text-slate-400 border-b border-slate-800">
                                      <th className="py-2 px-2.5 font-mono">Tanggal</th>
                                      <th className="py-2 px-2.5">Hari</th>
                                      <th className="py-2 px-2.5 font-mono text-amber-400">Kode WO</th>
                                      <th className="py-2 px-2.5">Deskripsi</th>
                                      <th className="py-2 px-2.5 text-right text-emerald-400">Jam Efektif</th>
                                      <th className="py-2 px-2.5 text-right text-amber-300">Jam Lembur</th>
                                      <th className="py-2 px-2.5 text-right text-cyan-300">Total</th>
                                    </tr>
                                  </thead>
                                  <tbody className="divide-y divide-slate-800 text-slate-300">
                                    {ts.lines.map(line => (
                                      <tr key={line.id} className="hover:bg-slate-900/40">
                                        <td className="py-2 px-2.5 font-mono text-slate-300 whitespace-nowrap">{formatDisplayDate(line.date)}</td>
                                        <td className="py-2 px-2.5 text-slate-400">{line.day || '-'}</td>
                                        <td className="py-2 px-2.5 font-mono font-bold text-amber-300 whitespace-nowrap">{line.work_order_code || '-'}</td>
                                        <td className="py-2 px-2.5 text-slate-200">{line.description || '-'}</td>
                                        <td className="py-2 px-2.5 text-right font-mono text-emerald-400">{(Number(line.effective_hours) || 0).toFixed(2)}</td>
                                        <td className="py-2 px-2.5 text-right font-mono text-amber-300">{(Number(line.overtime_hours) || 0).toFixed(2)}</td>
                                        <td className="py-2 px-2.5 text-right font-mono font-bold text-cyan-300">
                                          {((Number(line.effective_hours) || 0) + (Number(line.overtime_hours) || 0)).toFixed(2)}
                                        </td>
                                      </tr>
                                    ))}
                                  </tbody>
                                  <tfoot>
                                    <tr className="border-t border-slate-700 font-bold text-xs">
                                      <td colSpan={4} className="py-2 px-2.5 text-right text-slate-400">Total Jam</td>
                                      <td className="py-2 px-2.5 text-right font-mono text-emerald-400">{totalEff.toFixed(2)}</td>
                                      <td className="py-2 px-2.5 text-right font-mono text-amber-300">{totalOt.toFixed(2)}</td>
                                      <td className="py-2 px-2.5 text-right font-mono text-cyan-300">{(totalEff + totalOt).toFixed(2)}</td>
                                    </tr>
                                  </tfoot>
                                </table>
                              )}
                            </div>
                          )}
                        </div>
                      );
                    })}
                  </div>
                )}
              </div>
            )}
          </div>
        )}

        {/* ================= 3. PORTAL ORGANIK ================= */}
        {accessMode === 'organik' && !selectedDept && !selectedFormBiro && (
          <div className="space-y-5">
            <div className="flex items-center justify-between border-b border-slate-800 pb-3 flex-wrap gap-2">
              <div>
                <h2 className="text-lg font-bold text-white">Departemen Desain</h2>
                <span className="text-xs text-slate-400">Akses Pegawai Organik (PKWTT & PKWT)</span>
              </div>
              <div className="flex items-center gap-2 flex-wrap">
                {/* TOMBOL UPLOAD DIHAPUS UNTUK KABIRO */}
                <button
                  onClick={() => setShowKpi(true)}
                  className="px-2.5 py-1.5 bg-purple-600 hover:bg-purple-500 text-white rounded-lg text-xs font-semibold flex items-center gap-1 cursor-pointer"
                  title="Buka Dashboard KPI Individual"
                >
                  <TrendingUp className="w-3.5 h-3.5" /> Dashboard KPI
                </button>
                <input
                  type="text"
                  placeholder="Cari..."
                  value={searchQuery}
                  onChange={(e) => setSearchQuery(e.target.value)}
                  className="px-3 py-1.5 bg-slate-800 border border-slate-700 rounded-lg text-xs text-white focus:outline-none w-44"
                />
              </div>
            </div>
            <div className="grid grid-cols-1 sm:grid-cols-2 md:grid-cols-3 gap-3">
              {filteredDepartments.map((dept) => (
                <div key={dept.id} onClick={() => setSelectedDept(dept)}
                  className="bg-slate-900 border border-slate-800 hover:border-blue-500 rounded-xl p-4 cursor-pointer transition flex items-center justify-between">
                  <div>
                    <h4 className="font-semibold text-white text-sm">{dept.name}</h4>
                    <span className="text-xs text-slate-400">{dept.biros.length} Biro</span>
                  </div>
                  <ChevronRight className="w-4 h-4 text-slate-500" />
                </div>
              ))}
            </div>
          </div>
        )}

        {accessMode === 'organik' && selectedDept && !selectedFormBiro && (
          <div className="space-y-4">
            <button onClick={() => setSelectedDept(null)} className="px-3 py-1 text-xs bg-slate-800 hover:bg-slate-700 rounded border border-slate-700 flex items-center gap-1 cursor-pointer">
              <ArrowLeft className="w-3.5 h-3.5" /> Kembali
            </button>
            <div className="border-b border-slate-800 pb-2">
              <h2 className="text-base font-bold text-white">{selectedDept.name}</h2>
              <span className="text-xs text-slate-400">Daftar Biro Penugasan Pegawai Organik</span>
            </div>

            {/* Panel Rencana Tidak Masuk Minggu Ini (Time Off + Rencana dari Google Sheet) */}
            <DeptWeeklyTimeOffPanel
              deptName={selectedDept.name}
              members={allDeptMembers}
              wb={timeOffWorkbook}
              sisaCuti={sisaCuti}
            />

            {/* Baris Kadep (Hanya Tombol Rekap Absensi, sesuai departemen Kabiro) */}
            {(() => {
              const kadepList = getKadepForDept(allParsedFromExcel, selectedDept.name);
              if (kadepList.length > 0) {
                const allowedKadep = isMyDept(selectedDept.name);
                return (
                  <div className={`bg-slate-900 border rounded-xl p-3.5 flex flex-col sm:flex-row sm:items-center justify-between gap-3 mb-2 transition ${
                    allowedKadep ? 'border-slate-800 hover:border-purple-500/50' : 'border-slate-800/60 opacity-60 bg-slate-950/40'
                  }`}>
                    <div className="flex items-center gap-2">
                      <div className={`w-8 h-8 rounded-lg border flex items-center justify-center font-bold text-xs ${
                        allowedKadep ? 'bg-purple-500/10 border-purple-500/20 text-purple-400' : 'bg-slate-900 border-slate-800 text-slate-500'
                      }`}>K</div>
                      <div>
                        <div className="flex items-center gap-2 flex-wrap">
                          <span className={`font-semibold text-sm ${allowedKadep ? 'text-white' : 'text-slate-400'}`}>Kepala {selectedDept.name}</span>
                          {allowedKadep ? (
                            <span className="px-2 py-0.5 rounded text-[10px] font-bold bg-purple-500/15 text-purple-300 border border-purple-500/30">Kadep Anda</span>
                          ) : (
                            <span className="px-2 py-0.5 rounded text-[10px] font-mono text-slate-500 bg-slate-900 border border-slate-800 flex items-center gap-1">
                              <Lock className="w-2.5 h-2.5 text-slate-500" /> Terkunci
                            </span>
                          )}
                        </div>
                        <div className="text-[11px] text-slate-400">{kadepList.length} Pegawai</div>
                      </div>
                    </div>
                    <div className="flex items-center gap-1.5 flex-wrap">
                      {allowedKadep ? (
                        <button
                          onClick={() => {
                            setSelectedFormBiro({ biroName: `Kepala ${selectedDept.name}`, deptName: selectedDept.name });
                            setFormPageMode('absensi');
                          }}
                          className="px-2.5 py-1 bg-purple-600 hover:bg-purple-500 text-white font-semibold text-xs rounded cursor-pointer transition flex items-center gap-1"
                        >
                          <Clock className="w-3 h-3" />
                          <span>Rekap Absensi</span>
                        </button>
                      ) : (
                        <span className="text-[11px] text-slate-500 italic py-1 px-2">Tidak memiliki akses</span>
                      )}
                    </div>
                  </div>
                );
              }
              return null;
            })()}

            <div className="space-y-2">
              {selectedDept.biros.map((biro) => {
                const allowed = isMyBiro(biro.name);
                return (
                  <div key={biro.id} className={`bg-slate-900 border rounded-xl p-3.5 flex flex-col sm:flex-row sm:items-center justify-between gap-3 transition ${
                    allowed ? 'border-slate-800 hover:border-blue-500/50' : 'border-slate-800/60 opacity-60 bg-slate-950/40'
                  }`}>
                    <div className="flex items-center gap-2">
                      <span className={`font-semibold text-sm ${allowed ? 'text-white' : 'text-slate-400'}`}>{biro.name}</span>
                      {allowed ? (
                        <span className="px-2 py-0.5 rounded text-[10px] font-bold bg-blue-500/15 text-blue-400 border border-blue-500/30">Biro Anda</span>
                      ) : (
                        <span className="px-2 py-0.5 rounded text-[10px] font-mono text-slate-500 bg-slate-900 border border-slate-800 flex items-center gap-1">
                          <Lock className="w-2.5 h-2.5 text-slate-500" /> Terkunci
                        </span>
                      )}
                    </div>
                    <div className="flex items-center gap-1.5 flex-wrap">
                      {allowed ? (
                        <>
                          <button onClick={() => { setSelectedFormBiro({ biroName: biro.name, deptName: selectedDept.name }); setFormPageMode('members'); }}
                            className="px-2.5 py-1 bg-blue-600 hover:bg-blue-500 text-white font-semibold text-xs rounded cursor-pointer transition">Anggota</button>
                          <button onClick={() => { setSelectedFormBiro({ biroName: biro.name, deptName: selectedDept.name }); setFormPageMode('form'); }}
                            className="px-2.5 py-1 bg-emerald-600 hover:bg-emerald-500 text-white font-semibold text-xs rounded cursor-pointer transition">Form</button>
                          <button onClick={() => { setSelectedFormBiro({ biroName: biro.name, deptName: selectedDept.name }); setFormPageMode('absensi'); }}
                            className="px-2.5 py-1 bg-purple-600 hover:bg-purple-500 text-white font-semibold text-xs rounded cursor-pointer transition flex items-center gap-1">
                            <Clock className="w-3 h-3" />
                            <span>Rekap Absensi</span>
                          </button>
                        </>
                      ) : (
                        <span className="text-[11px] text-slate-500 italic py-1 px-2">Tidak memiliki akses</span>
                      )}
                    </div>
                  </div>
                );
              })}
            </div>
          </div>
        )}

        {accessMode === 'organik' && selectedFormBiro && (
          <div className="space-y-4">
            <button onClick={() => setSelectedFormBiro(null)} className="px-3 py-1 text-xs bg-slate-800 hover:bg-slate-700 rounded border border-slate-700 flex items-center gap-1 cursor-pointer">
              <ArrowLeft className="w-3.5 h-3.5" /> Kembali
            </button>
            <div className="bg-slate-900 border border-slate-800 rounded-xl p-3.5 flex flex-col sm:flex-row sm:items-center justify-between gap-3">
              <div>
                <h3 className="font-bold text-white text-sm">{selectedFormBiro.biroName}</h3>
                <div className="text-xs text-slate-400 font-mono flex items-center gap-2 mt-0.5">
                  <span>{currentBiroMembers.length} Pegawai Organik</span>
                  {activeDrawingSheetTitle && (
                    <span className="text-emerald-400 flex items-center gap-1">• <Sparkles className="w-3 h-3 text-amber-400" /> {activeDrawingSheetTitle}</span>
                  )}
                </div>
              </div>
              <div className="flex items-center gap-2 flex-wrap">
                {/* TOMBOL UPLOAD & PLANNER DIHAPUS UNTUK KABIRO */}
                <div className="flex gap-1 bg-slate-950 p-1 rounded-lg border border-slate-800 text-xs">
                  {/* Sembunyikan tab Anggota & Form khusus untuk Kadep */}
                  {!selectedFormBiro.biroName.startsWith('Kepala ') && (
                    <>
                      <button onClick={() => setFormPageMode('members')}
                        className={`px-3 py-1 rounded transition cursor-pointer ${formPageMode === 'members' ? 'bg-blue-600 text-white font-semibold' : 'text-slate-400 hover:text-white'}`}>
                        Anggota ({currentBiroMembers.length})
                      </button>
                      <button onClick={() => setFormPageMode('form')}
                        className={`px-3 py-1 rounded transition cursor-pointer ${formPageMode === 'form' ? 'bg-emerald-600 text-white font-semibold' : 'text-slate-400 hover:text-white'}`}>
                        Form
                      </button>
                    </>
                  )}
                  <button onClick={() => setFormPageMode('absensi')}
                    className={`px-3 py-1 rounded transition cursor-pointer flex items-center gap-1.5 ${formPageMode === 'absensi' ? 'bg-purple-600 text-white font-semibold' : 'text-slate-400 hover:text-white'}`}>
                    <Clock className="w-3.5 h-3.5 text-cyan-400" />
                    <span>Rekap Absensi &amp; Cuti</span>
                  </button>
                </div>
              </div>
            </div>

            {formPageMode === 'members' && (
              <div className="space-y-2.5">
                {currentBiroMembers.length > 0 ? currentBiroMembers.map((person) => {
                  const personTasks = allOrganicTasksList.filter(t => cleanText(t.pic) === cleanText(person.nama) || sameNameFuzzy(t.pic, person.nama));
                  const isExpanded = !!expandedCards[person.nama];
                  return (
                    <div key={`${person.nama}-${person.nip}`} className="bg-slate-900 border border-slate-800 rounded-xl overflow-hidden">
                      <div onClick={() => toggleAccordion(person.nama)} className="p-3.5 flex items-center justify-between cursor-pointer hover:bg-slate-800/40 transition">
                        <div className="flex items-center gap-3">
                          <div className="w-8 h-8 rounded-lg bg-blue-500/10 border border-blue-500/20 text-blue-400 flex items-center justify-center font-bold text-xs">{person.nama.charAt(0)}</div>
                          <div>
                            <div className="font-semibold text-white text-sm">{person.nama} <span className="text-xs font-mono text-cyan-400 font-normal">({person.status})</span></div>
                            <div className="text-xs text-slate-400 font-mono">NIP: {person.nip || '-'} • <span className="text-slate-400">{person.jabatan}</span></div>
                          </div>
                        </div>
                        <div className="flex items-center gap-3">
                          <span className="text-xs font-mono text-slate-400 hidden sm:inline">{personTasks.length} Tugas</span>
                          <div className={`p-1.5 rounded-lg bg-slate-950 border border-slate-800 text-slate-400 transition-transform duration-200 ${isExpanded ? 'text-blue-400' : ''}`}>
                            {isExpanded ? <ChevronUp className="w-4 h-4" /> : <ChevronDown className="w-4 h-4" />}
                          </div>
                        </div>
                      </div>
                      {isExpanded && (
                        <div className="p-3.5 border-t border-slate-800 bg-slate-950/60">
                          {personTasks.length > 0 ? (() => {
                            const drawingTasks = personTasks.filter(t => (t.type || 'Drawing').trim().toLowerCase() === 'drawing');
                            const nonDrawingTasks = personTasks.filter(t => (t.type || 'Drawing').trim().toLowerCase() !== 'drawing');
                            const hasHeldDrawing = drawingTasks.some(t => t.isExcluded);
                            return (
                              <div className="space-y-4">
                                {drawingTasks.length > 0 && (
                                  <div className="overflow-x-auto">
                                    <table className="w-full text-left text-xs">
                                      <thead><tr className="text-slate-400 border-b border-slate-800">
                                        <th className="py-2 px-2.5 w-8">#</th>
                                        <th className="py-2 px-2.5 font-mono text-amber-400">Jobcard</th>
                                        <th className="py-2 px-2.5">Type</th>
                                        <th className="py-2 px-2.5">Proyek</th>
                                        <th className="py-2 px-2.5">Deskripsi</th>
                                        <th className="py-2 px-2.5 text-center font-mono">Rev</th>
                                        <th className="py-2 px-2.5 font-mono text-cyan-400">Plan Start</th>
                                        <th className="py-2 px-2.5 font-mono text-cyan-400">Plan Finish</th>
                                        <th className="py-2 px-2.5 font-mono text-violet-300">Plan JO</th>
                                        <th className="py-2 px-2.5 font-mono text-emerald-400">Real JO</th>
                                        <th className="py-2 px-2.5 font-mono text-cyan-300">Release</th>
                                        {hasHeldDrawing && <th className="py-2 px-2.5 font-mono text-purple-400">Score</th>}
                                        <th className="py-2 px-2.5 text-center w-20">Aksi</th>
                                      </tr></thead>
                                      <tbody className="divide-y divide-slate-800 text-slate-300">
                                        {drawingTasks.map((task, tIdx) => {
                                          const jcKey = cleanText(task.kodeJc || '');
                                          const calculatedRealHours = jcKey ? realisasiMap.get(jcKey) : undefined;
                                          return (
                                            <tr key={task.id} className={`hover:bg-slate-900/40 ${task.isExcluded ? 'opacity-60 bg-rose-950/10' : ''}`}>
                                              <td className="py-2 px-2.5 text-slate-500 font-mono">{tIdx + 1}</td>
                                              <td className="py-2 px-2.5 font-mono font-bold text-amber-300">{task.kodeJc || <span className="text-slate-500 font-normal">-</span>}</td>
                                              <td className="py-2 px-2.5">
                                                <span className="text-[10px] px-1.5 py-0.5 rounded font-medium border bg-blue-500/10 text-blue-300 border-blue-500/30">
                                                  {task.type || 'Drawing'}
                                                </span>
                                              </td>
                                              <td className="py-2 px-2.5 text-emerald-400">{task.project}</td>
                                              <td className="py-2 px-2.5 text-slate-200">
                                                <div className={task.isExcluded ? 'text-slate-300' : ''}>{task.taskName}</div>
                                                {task.isExcluded && (
                                                  <div className="mt-1 inline-flex items-center gap-1.5 px-1.5 py-0.5 rounded bg-rose-500/15 border border-rose-500/30 text-[10px] text-rose-300">
                                                    <span className="font-bold">HOLD</span>
                                                    {typeof task.holdScore === 'number' && !isNaN(task.holdScore) && (
                                                      <span className="font-mono font-bold text-amber-300">· Score: {Math.round(task.holdScore * 10) / 10}%</span>
                                                    )}
                                                    {task.excludeComment && <span>· {task.excludeComment}</span>}
                                                  </div>
                                                )}
                                              </td>
                                              <td className="py-2 px-2.5 text-center font-mono text-slate-300">{task.rev || '0'}</td>
                                              <td className="py-2 px-2.5 font-mono text-[11px] text-slate-300">{formatDisplayDate(task.startDate)}</td>
                                              <td className="py-2 px-2.5 font-mono text-[11px] text-slate-300">{formatDisplayDate(task.endDate)}</td>
                                              <td className="py-2 px-2.5 font-mono text-violet-300">{task.jo ? String(task.jo).replace(/^#+/, '') : '-'}</td>
                                              <td className="py-2 px-2.5 font-mono font-bold">
                                                {calculatedRealHours !== undefined ? (
                                                  <span className="px-2 py-0.5 bg-emerald-500/10 text-emerald-400 border border-emerald-500/20 rounded">{Math.round(calculatedRealHours * 100) / 100}</span>
                                                ) : task.kodeJc ? <span className="text-slate-500 font-normal">0</span> : <span className="text-slate-600 font-normal">-</span>}
                                              </td>
                                              <td className="py-2 px-2.5 font-mono text-[11px]">
                                                <div className="flex items-center gap-1.5 group">
                                                  <span className="text-cyan-300 font-semibold">{formatDisplayDate(task.release)}</span>
                                                  <button onClick={(e) => { e.stopPropagation(); handleSyncReleaseFromDrive(task); }}
                                                    className="p-0.5 rounded text-slate-400 hover:text-amber-400 hover:bg-slate-800 transition cursor-pointer opacity-70 group-hover:opacity-100" title="Tarik Otomatis dari Link Google Drive">
                                                    <Sparkles className="w-3 h-3" />
                                                  </button>
                                                </div>
                                              </td>
                                              {hasHeldDrawing && (
                                                <td className="py-2 px-2.5 font-mono text-[11px]">
                                                  {task.isExcluded && typeof task.holdScore === 'number' && !isNaN(task.holdScore) ? (
                                                    <span className="px-2 py-0.5 rounded bg-purple-500/15 text-purple-300 border border-purple-500/30 font-bold text-xs">
                                                      {Math.round(task.holdScore * 10) / 10}%
                                                    </span>
                                                  ) : (
                                                    <span className="text-slate-600">-</span>
                                                  )}
                                                </td>
                                              )}
                                              <td className="py-2 px-2.5 text-center">
                                                <div className="flex items-center justify-center gap-1.5">
                                                  <button
                                                    onClick={(e) => { e.stopPropagation(); handleToggleExcludeClick(task); }}
                                                    className={`p-1.5 rounded border transition cursor-pointer ${
                                                      task.isExcluded
                                                        ? 'bg-rose-500/20 border-rose-500/50 hover:bg-rose-500/30'
                                                        : 'bg-amber-500/20 border-amber-500/50 hover:bg-amber-500/30'
                                                    }`}
                                                    title={
                                                      task.isExcluded
                                                        ? `HOLD${typeof task.holdScore === 'number' ? ` (Score: ${Math.round(task.holdScore * 10) / 10}%)` : ''}${task.excludeComment ? ` · ${task.excludeComment}` : ''} — Klik untuk lepas Hold`
                                                        : 'Aktif (Klik untuk Hold & isi nilai Score)'
                                                    }
                                                  >
                                                    <span className={`block w-2.5 h-2.5 rounded-full ${task.isExcluded ? 'bg-rose-500' : 'bg-amber-400'}`} />
                                                  </button>
                                                  <button 
                                                    onClick={(e) => { e.stopPropagation(); handleOpenEdit(task); }} 
                                                    className="p-1 rounded bg-slate-800 hover:bg-blue-500/20 text-slate-400 hover:text-blue-400 transition cursor-pointer"
                                                    title="Edit Tugas"
                                                  >
                                                    <Pencil className="w-3.5 h-3.5" />
                                                  </button>
                                                  <button 
                                                    onClick={(e) => { e.stopPropagation(); handleDeleteTask(task.id); }} 
                                                    className="p-1 rounded bg-slate-800 hover:bg-rose-500/20 text-slate-400 hover:text-rose-400 transition cursor-pointer"
                                                    title="Hapus Tugas"
                                                  >
                                                    <Trash2 className="w-3.5 h-3.5" />
                                                  </button>
                                                </div>
                                              </td>
                                            </tr>
                                          );
                                        })}
                                      </tbody>
                                    </table>
                                  </div>
                                )}

                                {nonDrawingTasks.length > 0 && (
                                  <div className={`overflow-x-auto ${drawingTasks.length > 0 ? 'pt-3 border-t border-slate-800' : ''}`}>
                                    <table className="w-full text-left text-xs">
                                      <thead><tr className="text-slate-400 border-b border-slate-800">
                                        <th className="py-2 px-2.5 w-8">#</th>
                                        <th className="py-2 px-2.5 font-mono text-amber-400">Jobcard</th>
                                        <th className="py-2 px-2.5">Type</th>
                                        <th className="py-2 px-2.5">Proyek</th>
                                        <th className="py-2 px-2.5">Deskripsi</th>
                                        <th className="py-2 px-2.5 text-center font-mono">Rev</th>
                                        <th className="py-2 px-2.5 font-mono text-cyan-400">Plan Start</th>
                                        <th className="py-2 px-2.5 font-mono text-cyan-400">Plan Finish</th>
                                        <th className="py-2 px-2.5 font-mono text-violet-300">Plan JO</th>
                                        <th className="py-2 px-2.5 font-mono text-emerald-400">Real JO</th>
                                        <th className="py-2 px-2.5 font-mono text-teal-400">Release Finish</th>
                                        <th className="py-2 px-2.5 font-mono text-purple-400">Score</th>
                                        <th className="py-2 px-2.5 text-center w-20">Aksi</th>
                                      </tr></thead>
                                      <tbody className="divide-y divide-slate-800 text-slate-300">
                                        {nonDrawingTasks.map((task, tIdx) => {
                                          const jcKey = cleanText(task.kodeJc || '');
                                          const realJoFromFinish = calculateRealJoFromReleaseFinish(task.startDate, task.releaseFinish || '');
                                          const calculatedRealHours = realJoFromFinish !== null
                                            ? realJoFromFinish
                                            : (jcKey ? realisasiMap.get(jcKey) : undefined);
                                          return (
                                            <tr key={task.id} className={`hover:bg-slate-900/40 ${task.isExcluded ? 'opacity-60 bg-rose-950/10' : ''}`}>
                                              <td className="py-2 px-2.5 text-slate-500 font-mono">{tIdx + 1}</td>
                                              <td className="py-2 px-2.5 font-mono font-bold text-amber-300">{task.kodeJc || <span className="text-slate-500 font-normal">-</span>}</td>
                                              <td className="py-2 px-2.5">
                                                <span className={`text-[10px] px-1.5 py-0.5 rounded font-medium border ${
                                                  task.type === 'Evatek' ? 'bg-purple-500/10 text-purple-300 border-purple-500/30' :
                                                  task.type === 'Tender' ? 'bg-amber-500/10 text-amber-300 border-amber-500/30' :
                                                  task.type === 'Modeling' ? 'bg-emerald-500/10 text-emerald-300 border-emerald-500/30' :
                                                  'bg-slate-800 text-slate-300 border-slate-700'
                                                }`}>
                                                  {task.type}
                                                </span>
                                              </td>
                                              <td className="py-2 px-2.5 text-emerald-400">{task.project}</td>
                                              <td className="py-2 px-2.5 text-slate-200">
                                                <div className={task.isExcluded ? 'text-slate-300' : ''}>{task.taskName}</div>
                                                {task.isExcluded && (
                                                  <div className="mt-1 inline-flex items-center gap-1.5 px-1.5 py-0.5 rounded bg-rose-500/15 border border-rose-500/30 text-[10px] text-rose-300">
                                                    <span className="font-bold">HOLD</span>
                                                    {typeof task.holdScore === 'number' && !isNaN(task.holdScore) && (
                                                      <span className="font-mono font-bold text-amber-300">· Score: {Math.round(task.holdScore * 10) / 10}%</span>
                                                    )}
                                                    {task.excludeComment && <span>· {task.excludeComment}</span>}
                                                  </div>
                                                )}
                                              </td>
                                              <td className="py-2 px-2.5 text-center font-mono text-slate-300">{task.rev || '0'}</td>
                                              <td className="py-2 px-2.5 font-mono text-[11px] text-slate-300">{formatDisplayDate(task.startDate)}</td>
                                              <td className="py-2 px-2.5 font-mono text-[11px] text-slate-300">{formatDisplayDate(task.endDate)}</td>
                                              <td className="py-2 px-2.5 font-mono text-violet-300">{task.jo ? String(task.jo).replace(/^#+/, '') : '-'}</td>
                                              <td className="py-2 px-2.5 font-mono font-bold">
                                                {calculatedRealHours !== undefined ? (
                                                  <span className="px-2 py-0.5 bg-emerald-500/10 text-emerald-400 border border-emerald-500/20 rounded">{Math.round(calculatedRealHours * 100) / 100}</span>
                                                ) : task.kodeJc ? <span className="text-slate-500 font-normal">0</span> : <span className="text-slate-600 font-normal">-</span>}
                                              </td>
                                              <td className="py-2 px-2.5 font-mono text-[11px]">
                                                {editingReleaseFinishId === task.id ? (
                                                  <div className="flex items-center gap-1">
                                                    <input type="date" value={editingReleaseFinishVal} onChange={(e) => setEditingReleaseFinishVal(e.target.value)}
                                                      style={{ colorScheme: 'dark' }} className="px-1.5 py-0.5 bg-slate-900 border border-teal-500 rounded text-xs text-white" autoFocus />
                                                    <button onClick={() => handleQuickSaveReleaseFinish(task.id, editingReleaseFinishVal)} className="p-1 text-emerald-400 hover:text-emerald-300 hover:bg-emerald-500/20 rounded cursor-pointer" title="Simpan Release Finish">
                                                      <Check className="w-3 h-3" />
                                                    </button>
                                                    <button onClick={() => setEditingReleaseFinishId(null)} className="p-1 text-slate-400 hover:text-rose-400 hover:bg-rose-500/20 rounded cursor-pointer" title="Batal">
                                                      <X className="w-3 h-3" />
                                                    </button>
                                                  </div>
                                                ) : (
                                                  <div className="flex items-center gap-1.5 group">
                                                    <span className="text-teal-300 font-semibold">{formatDisplayDate(task.releaseFinish)}</span>
                                                    <button onClick={(e) => { e.stopPropagation(); setEditingReleaseFinishId(task.id); setEditingReleaseFinishVal(parseToStandardDate(task.releaseFinish) || ''); }}
                                                      className="p-0.5 rounded text-slate-400 hover:text-teal-300 hover:bg-slate-800 transition cursor-pointer opacity-70 group-hover:opacity-100" title="Edit Tanggal Release Finish (1 hari = 8 jam Real JO)">
                                                      <Pencil className="w-3 h-3" />
                                                    </button>
                                                  </div>
                                                )}
                                              </td>
                                              <td className="py-2 px-2.5 font-mono text-[11px]">
                                                {editingScoreId === task.id ? (
                                                  <div className="flex items-center gap-1">
                                                    <input
                                                      type="number"
                                                      min={1}
                                                      max={100}
                                                      step="0.1"
                                                      value={editingScoreVal}
                                                      onChange={(e) => setEditingScoreVal(e.target.value)}
                                                      onKeyDown={(e) => {
                                                        if (e.key === 'Enter') handleQuickSaveScore(task.id, editingScoreVal);
                                                        if (e.key === 'Escape') { setEditingScoreId(null); setEditingScoreVal(''); }
                                                      }}
                                                      placeholder="1-100"
                                                      className="w-16 px-1.5 py-0.5 bg-slate-900 border border-purple-500 rounded text-xs text-white font-mono"
                                                      autoFocus
                                                    />
                                                    <button onClick={() => handleQuickSaveScore(task.id, editingScoreVal)} className="p-1 text-emerald-400 hover:text-emerald-300 hover:bg-emerald-500/20 rounded cursor-pointer" title="Simpan Score">
                                                      <Check className="w-3 h-3" />
                                                    </button>
                                                    <button onClick={() => { setEditingScoreId(null); setEditingScoreVal(''); }} className="p-1 text-slate-400 hover:text-rose-400 hover:bg-rose-500/20 rounded cursor-pointer" title="Batal">
                                                      <X className="w-3 h-3" />
                                                    </button>
                                                  </div>
                                                ) : (
                                                  <div className="flex items-center gap-1.5 group">
                                                    {(() => {
                                                      const dispScore = task.isExcluded && typeof task.holdScore === 'number' && !isNaN(task.holdScore)
                                                        ? task.holdScore
                                                        : task.score;
                                                      return typeof dispScore === 'number' && !isNaN(dispScore) ? (
                                                        <span className="px-2 py-0.5 rounded bg-purple-500/15 text-purple-300 border border-purple-500/30 font-bold text-xs">
                                                          {Math.round(dispScore * 10) / 10}%
                                                        </span>
                                                      ) : (
                                                        <span className="text-slate-500 italic text-[11px]">Belum dinilai</span>
                                                      );
                                                    })()}
                                                    <button
                                                      onClick={(e) => {
                                                        e.stopPropagation();
                                                        setEditingScoreId(task.id);
                                                        setEditingScoreVal(typeof task.score === 'number' && !isNaN(task.score) ? String(task.score) : '');
                                                      }}
                                                      className="p-0.5 rounded text-slate-400 hover:text-purple-400 hover:bg-slate-800 transition cursor-pointer"
                                                      title="Edit Nilai Score (1–100; jika 100 otomatis isi Release Finish hari ini)"
                                                    >
                                                      <Pencil className="w-3 h-3" />
                                                    </button>
                                                  </div>
                                                )}
                                              </td>
                                              <td className="py-2 px-2.5 text-center">
                                                <div className="flex items-center justify-center gap-1.5">
                                                  <button
                                                    onClick={(e) => { e.stopPropagation(); handleToggleExcludeClick(task); }}
                                                    className={`p-1.5 rounded border transition cursor-pointer ${
                                                      task.isExcluded
                                                        ? 'bg-rose-500/20 border-rose-500/50 hover:bg-rose-500/30'
                                                        : 'bg-amber-500/20 border-amber-500/50 hover:bg-amber-500/30'
                                                    }`}
                                                    title={
                                                      task.isExcluded
                                                        ? `HOLD${typeof task.holdScore === 'number' ? ` (Score: ${Math.round(task.holdScore * 10) / 10}%)` : ''}${task.excludeComment ? ` · ${task.excludeComment}` : ''} — Klik untuk lepas Hold`
                                                        : 'Aktif (Klik untuk Hold & isi nilai Score)'
                                                    }
                                                  >
                                                    <span className={`block w-2.5 h-2.5 rounded-full ${task.isExcluded ? 'bg-rose-500' : 'bg-amber-400'}`} />
                                                  </button>
                                                  <button 
                                                    onClick={(e) => { e.stopPropagation(); handleOpenEdit(task); }} 
                                                    className="p-1 rounded bg-slate-800 hover:bg-blue-500/20 text-slate-400 hover:text-blue-400 transition cursor-pointer"
                                                    title="Edit Tugas"
                                                  >
                                                    <Pencil className="w-3.5 h-3.5" />
                                                  </button>
                                                  <button 
                                                    onClick={(e) => { e.stopPropagation(); handleDeleteTask(task.id); }} 
                                                    className="p-1 rounded bg-slate-800 hover:bg-rose-500/20 text-slate-400 hover:text-rose-400 transition cursor-pointer"
                                                    title="Hapus Tugas"
                                                  >
                                                    <Trash2 className="w-3.5 h-3.5" />
                                                  </button>
                                                </div>
                                              </td>
                                            </tr>
                                          );
                                        })}
                                      </tbody>
                                    </table>
                                  </div>
                                )}
                              </div>
                            );
                          })() : <div className="text-xs text-slate-500 py-3 text-center italic">Belum ada tugas. Buka tab <b>Form</b> di atas untuk menambahkan penugasan.</div>}
                        </div>
                      )}
                    </div>
                  );
                }) : <div className="py-8 text-center text-xs text-slate-500 bg-slate-900 border border-slate-800 rounded-xl">Tidak ada personil organik di biro ini (Silakan upload Master IM4 terlebih dahulu)</div>}
              </div>
            )}

            {formPageMode === 'form' && (
              <div className="bg-slate-900 border border-slate-800 rounded-xl p-5">
                <form onSubmit={handleSubmitForm} className="space-y-4 text-xs">
                  {/* 1. Informasi Personel & Proyek */}
                  <div className="bg-slate-950/60 border border-slate-800/80 rounded-xl p-3.5 space-y-3">
                    <div className="text-[11px] font-bold text-white flex items-center gap-1.5 border-b border-slate-800/80 pb-2">
                      <Users className="w-3.5 h-3.5 text-blue-400" />
                      <span>1. Informasi Personel &amp; Proyek</span>
                    </div>
                    <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
                      <div className="md:col-span-2">
                        <label className="block text-slate-400 mb-1">Nama Personel (Organik) <span className="text-rose-400">*</span></label>
                        <SearchableSelect
                          options={currentBiroMembers.map(p => ({ value: p.nama, label: `${p.nama} (${p.status})` }))}
                          value={formData.nama}
                          onChange={(val) => setFormData(prev => ({ ...prev, nama: val }))}
                          allowCustom
                          customAddLabel="+ Tambah Personel Organik"
                          onAddCustom={(val) => {
                            const trimmed = val.trim();
                            if (trimmed) setFormData(prev => ({ ...prev, nama: trimmed }));
                          }}
                          placeholder="Ketik atau pilih nama personel organik..."
                          required
                        />
                      </div>
                      <div>
                        <label className="block text-slate-400 mb-1">Kode Proyek <span className="text-rose-400">*</span></label>
                        <SearchableSelect options={projectOptions} value={formData.kodeProyek} onChange={(val) => handleProjectChange(val)}
                          placeholder="Ketik kode proyek (contoh: M000313)..." required />
                      </div>
                      <div>
                        <label className="block text-slate-400 mb-1">Type Pekerjaan <span className="text-rose-400">*</span></label>
                        <select
                          value={formData.type || 'Drawing'}
                          onChange={(e) => setFormData(prev => ({ ...prev, type: e.target.value }))}
                          className="w-full px-3 py-2 bg-slate-950 border border-slate-700 rounded-lg text-white focus:outline-none cursor-pointer"
                        >
                          {TASK_TYPE_OPTIONS.map(opt => (
                            <option key={opt} value={opt}>{opt}</option>
                          ))}
                        </select>
                      </div>
                    </div>
                  </div>

                  {/* 2. Detail Gambar, Deskripsi & Plan JO (Berurutan) */}
                  <div className="bg-slate-950/60 border border-slate-800/80 rounded-xl p-3.5 space-y-3">
                    <div className="text-[11px] font-bold text-white flex items-center gap-1.5 border-b border-slate-800/80 pb-2">
                      <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-400" />
                      <span>2. Detail Gambar, Deskripsi &amp; Plan JO</span>
                    </div>
                    <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
                      {/* Drawing Number */}
                      <div className="md:col-span-2">
                        <div className="flex items-center justify-between mb-1">
                          <label className="text-slate-400">Drawing Number</label>
                          {isFetchingDrawing && <span className="text-[10px] text-amber-400 animate-pulse font-mono">Mengambil dari Drive...</span>}
                        </div>
                        <SearchableSelect
                          options={formDrawingOpts.numberOptions}
                          value={formData.drawingNumber}
                          onChange={handleDrawingNumberChange}
                          allowCustom
                          customAddLabel="+ Tambah Drawing Number"
                          onAddCustom={(val) => setCustomDrawingNumbers(addCustomListByKey(CUSTOM_DWG_NO_KEY, val))}
                          placeholder="Ketik / pilih no dwg (misal: E25291.01100)..."
                        />
                      </div>

                      {/* Drawing Name */}
                      <div className="md:col-span-2">
                        <div className="flex items-center justify-between mb-1">
                          <label className="text-slate-400">Drawing Name</label>
                          {isDrawingNameLocked && <span className="text-[10px] text-amber-400/80 font-mono">Terkunci dari Drawing Control</span>}
                        </div>
                        {isDrawingNameLocked ? (
                          <input
                            type="text"
                            readOnly
                            value={formData.drawingName}
                            title="Otomatis terkunci dari data Drawing Control"
                            className="w-full px-3 py-2 bg-slate-900/60 border border-slate-800 rounded-lg text-slate-400 cursor-not-allowed font-medium"
                          />
                        ) : (
                          <SearchableSelect
                            options={formDrawingOpts.nameOptions}
                            value={formData.drawingName}
                            onChange={handleDrawingNameChange}
                            allowCustom
                            customAddLabel="+ Tambah Drawing Name"
                            onAddCustom={(val) => setCustomDrawingNames(addCustomListByKey(CUSTOM_DWG_NAME_KEY, val))}
                            placeholder="Ketik / pilih nama gambar (misal: Shaft Protection)..."
                            required={!formData.drawingNumber}
                          />
                        )}
                      </div>

                      {/* Deskripsi Tugas */}
                      <div className="md:col-span-2">
                        <div className="flex items-center justify-between mb-1">
                          <label className="text-slate-400">Deskripsi Tugas <span className="text-[10px] text-slate-500 font-normal">(Opsional)</span></label>
                          <span className="text-[10px] text-cyan-400 font-mono">Bisa diedit</span>
                        </div>
                        <input
                          type="text"
                          value={formData.taskName}
                          onChange={(e) => setFormData(prev => ({ ...prev, taskName: e.target.value }))}
                          placeholder="Ketik deskripsi tugas / pekerjaan (opsional)..."
                          className="w-full px-3 py-2 bg-slate-950 border border-slate-700 rounded-lg text-white font-medium text-xs focus:outline-none focus:border-blue-500"
                        />
                      </div>

                      {/* Plan JO & Rev */}
                      <div>
                        <div className="flex items-center justify-between mb-1">
                          <label className="text-slate-400">Plan JO (Jam Kerja) <span className="text-rose-400">*</span></label>
                          {isDrawingJoLocked && <span className="text-[10px] text-amber-400/80 font-mono">Terkunci dari Drawing Control</span>}
                        </div>
                        <input type="text" inputMode="decimal" value={formData.jo}
                          onChange={(e) => {
                            const newJo = e.target.value.replace(',', '.').replace(/[^0-9.]/g, '');
                            const dcFinish = formDrawingPlanInfo.planFinish;
                            const calcFinish = calculatePlanFinish(formData.startDate, newJo);
                            setFormData(prev => ({
                              ...prev,
                              jo: newJo,
                              endDate: dcFinish ? dcFinish : (newJo ? (calcFinish || prev.endDate) : ''),
                            }));
                          }}
                          placeholder="Contoh: 24" required
                          readOnly={isDrawingJoLocked}
                          className={`w-full px-3 py-2 rounded-lg font-mono ${
                            isDrawingJoLocked
                              ? 'bg-slate-900/60 border border-slate-800 text-slate-400 cursor-not-allowed'
                              : 'bg-slate-950 border border-slate-700 text-white'
                          }`} />
                      </div>

                      <div>
                        <div className="flex items-center justify-between mb-1">
                          <label className="text-slate-400">Rev (Revisi)</label>
                          {isDrawingNumberExisting && <span className="text-[10px] text-amber-400/80 font-mono">Terkunci dari kolom rev</span>}
                        </div>
                        <input type="text" value={formData.rev}
                          onChange={(e) => {
                            const newRev = e.target.value;
                            const cleanProj = cleanText(formData.kodeProyek || '');
                            const rows = drawingControlMap[cleanProj] || [];
                            let autoRel = '';
                            const exactMatch = rows.find(r => {
                              const cFull = cleanText(r.fullDeskripsi); const cName = cleanText(r.drawingName);
                              const isRevMatch = String(r.rev || '0').trim() === String(newRev).trim();
                              const isNameMatch = cFull === cleanText(formData.taskName) || (cName && cleanText(formData.taskName).includes(cName));
                              return isNameMatch && isRevMatch;
                            });
                            if (exactMatch && exactMatch.finishDate) autoRel = parseToStandardDate(exactMatch.finishDate);
                            else autoRel = '';
                            setFormData(prev => ({ ...prev, rev: newRev, release: autoRel }));
                          }}
                          readOnly={isDrawingNumberExisting}
                          placeholder="0"
                          className={`w-full px-3 py-2 rounded-lg font-mono ${
                            isDrawingNumberExisting
                              ? 'bg-slate-900/60 border border-slate-800 text-slate-400 cursor-not-allowed'
                              : 'bg-slate-950 border border-slate-700 text-white'
                          }`} />
                      </div>
                    </div>
                  </div>

                  {/* 3. Jadwal Pelaksanaan */}
                  <div className="bg-slate-950/60 border border-slate-800/80 rounded-xl p-3.5 space-y-3">
                    <div className="text-[11px] font-bold text-white flex items-center gap-1.5 border-b border-slate-800/80 pb-2">
                      <Clock className="w-3.5 h-3.5 text-cyan-400" />
                      <span>3. Jadwal Pelaksanaan</span>
                    </div>
                    <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
                      <div>
                        <label className="block text-slate-400 mb-1">Plan Start <span className="text-rose-400">*</span></label>
                        <input type="date" value={formData.startDate}
                          onChange={(e) => {
                            const newStart = e.target.value;
                            const dcFinish = formDrawingPlanInfo.planFinish;
                            const useDcFinish = Boolean(dcFinish) && (newStart === formDrawingPlanInfo.planStart || !formData.jo);
                            const calcFinish = calculatePlanFinish(newStart, formData.jo);
                            setFormData(prev => ({
                              ...prev,
                              startDate: newStart,
                              endDate: useDcFinish ? dcFinish : (calcFinish || prev.endDate),
                            }));
                          }}
                          required style={{ colorScheme: 'dark' }}
                          className="w-full px-3 py-2 bg-slate-950 border border-slate-700 rounded-lg text-white focus:outline-none cursor-pointer" />
                      </div>
                      <div>
                        <div className="flex items-center justify-between mb-1">
                          <label className="text-slate-400">Plan Finish <span className="text-rose-400">*</span></label>
                          {formDrawingPlanInfo.planFinish && formData.endDate === formDrawingPlanInfo.planFinish ? (
                            <span className="text-[10px] text-amber-400/80 font-mono">Otomatis dari Drawing Control · Bisa diedit</span>
                          ) : formData.jo && formData.startDate ? (
                            <span className="text-[10px] text-cyan-400 font-mono">Otomatis (Plan JO ÷ 8 jam) · Bisa diedit</span>
                          ) : null}
                        </div>
                        <input type="date" value={formData.endDate} onChange={(e) => setFormData(prev => ({ ...prev, endDate: e.target.value }))}
                          required style={{ colorScheme: 'dark' }}
                          className="w-full px-3 py-2 bg-slate-950 border border-slate-700 rounded-lg text-white focus:outline-none cursor-pointer" />
                      </div>
                    </div>
                  </div>

                  <div className="flex justify-end pt-2">
                    <button type="submit" className="px-5 py-2 bg-emerald-600 hover:bg-emerald-500 text-white font-bold rounded-lg cursor-pointer transition shadow-md">
                      Simpan Tugas
                    </button>
                  </div>
                </form>
              </div>
            )}

            {formPageMode === 'absensi' && (
              <CutiSakitPanel
                biroName={selectedFormBiro.biroName}
                members={currentBiroMembers}
                wb={timeOffWorkbook}
                sisaCuti={sisaCuti}
              />
            )}
          </div>
        )}
      </main>

      {/* ✅ Modal Edit Task (Tetap ada agar Kabiro bisa mengedit tugas yang salah input) */}
      {editingTask && (
        <div className="fixed inset-0 z-50 bg-black/75 backdrop-blur-sm flex items-center justify-center p-4">
          <div className="bg-slate-900 border border-slate-800 rounded-2xl w-full max-w-lg overflow-hidden shadow-2xl animate-fadeIn">
            <div className="p-3.5 bg-slate-950 border-b border-slate-800 flex items-center justify-between">
              <span className="font-bold text-xs text-white flex items-center gap-1.5">
                <Pencil className="w-3.5 h-3.5 text-blue-400" /> Edit Penugasan — {editingTask.pic}
              </span>
              <button onClick={() => setEditingTask(null)} className="text-slate-400 hover:text-white cursor-pointer">
                <X className="w-4 h-4" />
              </button>
            </div>

            <form onSubmit={handleSaveEdit} className="p-4 space-y-3.5 text-xs">
              {/* Baris 1: Type & Proyek */}
              <div className="grid grid-cols-2 gap-3">
                <div>
                  <label className="block text-slate-400 mb-1">Type Pekerjaan <span className="text-rose-400">*</span></label>
                  <select
                    value={editFormData.type || 'Drawing'}
                    onChange={(e) => setEditFormData(prev => ({ ...prev, type: e.target.value }))}
                    className="w-full px-3 py-2 bg-slate-950 border border-slate-700 rounded-lg text-white focus:outline-none cursor-pointer"
                  >
                    {TASK_TYPE_OPTIONS.map(opt => (
                      <option key={opt} value={opt}>{opt}</option>
                    ))}
                  </select>
                </div>
                <div>
                  <label className="block text-slate-400 mb-1">Kode Proyek <span className="text-rose-400">*</span></label>
                  <SearchableSelect
                    options={projectOptions}
                    value={editFormData.project}
                    onChange={(val) => {
                      setEditFormData(prev => ({ ...prev, project: val }));
                      fetchDrawingControlForProject(val);
                    }}
                    placeholder="Ketik kode proyek..."
                    required
                  />
                </div>
              </div>

              {/* Baris 2: Drawing Number & Drawing Name */}
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                <div>
                  <label className="block text-slate-400 mb-1">Drawing Number</label>
                  <SearchableSelect
                    options={editDrawingOpts.numberOptions}
                    value={editFormData.drawingNumber}
                    onChange={(val) => {
                      const cleanProj = cleanText(editFormData.project || '');
                      const rows = drawingControlMap[cleanProj] || [];
                      let nextName = editFormData.drawingName;
                      let newRelease = editFormData.release;
                      let newRev = editFormData.rev;
                      const cNo = cleanText(val);
                      if (cNo && rows.length > 0) {
                        const matchingRows = rows.filter(r => cleanText(r.noDwg) === cNo);
                        if (matchingRows.length > 0) {
                          const matchAny = matchingRows[matchingRows.length - 1];
                          if (matchAny) {
                            if (matchAny.drawingName) nextName = matchAny.drawingName;
                            if (matchAny.finishDate) newRelease = parseToStandardDate(matchAny.finishDate);
                            if (matchAny.rev !== undefined && matchAny.rev !== '') newRev = matchAny.rev;
                          }
                        }
                      }
                      const combined = combineDrawingParts(val, nextName);
                      const plan = findDrawingPlanInfo(rows, val, nextName, newRev);
                      const resolvedJo = plan.jo ? plan.jo : (isEditDrawingJoLocked ? '' : editFormData.jo);
                      const effectiveStart = plan.planStart || editFormData.startDate;
                      let autoEnd = editFormData.endDate;
                      if (plan.planFinish) {
                        autoEnd = plan.planFinish;
                      } else if (effectiveStart && resolvedJo) {
                        const calcFinish = calculatePlanFinish(effectiveStart, resolvedJo);
                        if (calcFinish) autoEnd = calcFinish;
                      }
                      setEditFormData(prev => ({
                        ...prev,
                        drawingNumber: val,
                        drawingName: nextName,
                        taskName: combined,
                        release: newRelease,
                        rev: plan.rev || newRev,
                        startDate: effectiveStart,
                        endDate: autoEnd,
                        jo: resolvedJo,
                      }));
                    }}
                    allowCustom
                    customAddLabel="+ Tambah Drawing Number"
                    onAddCustom={(val) => setCustomDrawingNumbers(addCustomListByKey(CUSTOM_DWG_NO_KEY, val))}
                    placeholder="Ketik nomor gambar..."
                  />
                </div>
                <div>
                  <div className="flex items-center justify-between mb-1">
                    <label className="text-slate-400">Drawing Name</label>
                    {isEditDrawingNameLocked && <span className="text-[10px] text-amber-400/80 font-mono">Terkunci</span>}
                  </div>
                  {isEditDrawingNameLocked ? (
                    <input
                      type="text"
                      readOnly
                      value={editFormData.drawingName}
                      title="Otomatis terkunci dari data Drawing Control"
                      className="w-full px-3 py-2 bg-slate-900/60 border border-slate-800 rounded-lg text-slate-400 cursor-not-allowed font-medium"
                    />
                  ) : (
                    <SearchableSelect
                      options={editDrawingOpts.nameOptions}
                      value={editFormData.drawingName}
                      onChange={(val) => {
                        const cleanProj = cleanText(editFormData.project || '');
                        const rows = drawingControlMap[cleanProj] || [];
                        let nextNo = editFormData.drawingNumber;
                        let newRelease = editFormData.release;
                        let newRev = editFormData.rev;
                        const cName = cleanText(val);
                        if (cName && rows.length > 0) {
                          const matchingRows = rows.filter(r => cleanText(r.drawingName) === cName);
                          if (matchingRows.length > 0) {
                            const matchAny = matchingRows[matchingRows.length - 1];
                            if (matchAny) {
                              if (matchAny.noDwg) nextNo = matchAny.noDwg;
                              if (matchAny.finishDate) newRelease = parseToStandardDate(matchAny.finishDate);
                              if (matchAny.rev !== undefined && matchAny.rev !== '') newRev = matchAny.rev;
                            }
                          }
                        }
                        const combined = combineDrawingParts(nextNo, val);
                        const plan = findDrawingPlanInfo(rows, nextNo, val, newRev);
                        const resolvedJo = plan.jo ? plan.jo : (isEditDrawingJoLocked ? '' : editFormData.jo);
                        const effectiveStart = plan.planStart || editFormData.startDate;
                        let autoEnd = editFormData.endDate;
                        if (plan.planFinish) {
                          autoEnd = plan.planFinish;
                        } else if (effectiveStart && resolvedJo) {
                          const calcFinish = calculatePlanFinish(effectiveStart, resolvedJo);
                          if (calcFinish) autoEnd = calcFinish;
                        }
                        setEditFormData(prev => ({
                          ...prev,
                          drawingNumber: nextNo,
                          drawingName: val,
                          taskName: combined,
                          release: newRelease,
                          rev: plan.rev || newRev,
                          startDate: effectiveStart,
                          endDate: autoEnd,
                          jo: resolvedJo,
                        }));
                      }}
                      allowCustom
                      customAddLabel="+ Tambah Drawing Name"
                      onAddCustom={(val) => setCustomDrawingNames(addCustomListByKey(CUSTOM_DWG_NAME_KEY, val))}
                      placeholder="Ketik nama gambar..."
                      required={!editFormData.drawingNumber}
                    />
                  )}
                </div>
              </div>

              {/* Baris 3: Rev, Plan JO, dan Jobcard */}
              <div className="grid grid-cols-2 sm:grid-cols-3 gap-3">
                {accessMode === 'organik' && (
                  <div>
                    <div className="flex items-center justify-between mb-1">
                      <label className="text-slate-400">Rev (Revisi)</label>
                      {isEditDrawingNumberExisting && <span className="text-[10px] text-amber-400/80 font-mono">Terkunci</span>}
                    </div>
                    <input
                      type="text"
                      value={editFormData.rev}
                      onChange={(e) => {
                        const newRev = e.target.value;
                        const cleanProj = cleanText(editFormData.project || '');
                        const rows = drawingControlMap[cleanProj] || [];
                        let autoRel = '';
                        const exactMatch = rows.find(r => {
                          const cFull = cleanText(r.fullDeskripsi);
                          const cDwg = cleanText(r.noDwg);
                          const cName = cleanText(r.drawingName);
                          const rowRev = String(r.rev || '0').trim();
                          const isRevMatch = rowRev === String(newRev).trim();
                          const isNameMatch = cleanText(editFormData.taskName).includes(cDwg) || cleanText(editFormData.taskName).includes(cName) || cFull.includes(cleanText(editFormData.taskName));
                          return isNameMatch && isRevMatch;
                        });
                        if (exactMatch && exactMatch.finishDate) {
                          autoRel = parseToStandardDate(exactMatch.finishDate);
                        } else {
                          autoRel = '';
                        }
                        setEditFormData(prev => ({ ...prev, rev: newRev, release: autoRel }));
                      }}
                      readOnly={isEditDrawingNumberExisting}
                      placeholder="0"
                      className={`w-full px-3 py-2 rounded-lg font-mono ${
                        isEditDrawingNumberExisting
                          ? 'bg-slate-900/60 border border-slate-800 text-slate-400 cursor-not-allowed'
                          : 'bg-slate-950 border border-slate-700 text-white'
                      }`}
                    />
                  </div>
                )}
                <div>
                  <div className="flex items-center justify-between mb-1">
                    <label className="text-slate-400">
                      {accessMode === 'organik' ? 'Plan JO' : 'Plan JO (Jam Kerja)'}
                    </label>
                    {isEditDrawingJoLocked && <span className="text-[10px] text-amber-400/80 font-mono">Terkunci</span>}
                  </div>
                  <input
                    type="text"
                    inputMode="decimal"
                    value={editFormData.jo}
                    onChange={(e) => {
                      const newJo = e.target.value.replace(',', '.').replace(/[^0-9.]/g, '');
                      const dcFinish = editDrawingPlanInfo.planFinish;
                      const calcFinish = calculatePlanFinish(editFormData.startDate, newJo);
                      setEditFormData(prev => ({
                        ...prev,
                        jo: newJo,
                        endDate: dcFinish ? dcFinish : (newJo ? (calcFinish || prev.endDate) : prev.endDate),
                      }));
                    }}
                    readOnly={isEditDrawingJoLocked}
                    required={accessMode !== 'organik'}
                    placeholder={accessMode === 'organik' ? 'Contoh: 24' : 'Contoh: 24'}
                    className={`w-full px-3 py-2 rounded-lg font-mono ${
                      isEditDrawingJoLocked
                        ? 'bg-slate-900/60 border border-slate-800 text-slate-400 cursor-not-allowed'
                        : 'bg-slate-950 border border-slate-700 text-white'
                    }`}
                  />
                </div>
                <div className={accessMode === 'organik' ? '' : 'col-span-1'}>
                  <label className="block text-slate-400 mb-1">
                    {accessMode === 'organik' ? 'Jobcard' : 'Kode WO'}
                  </label>
                  <input
                    type="text"
                    value={editFormData.kodeJc}
                    onChange={(e) => setEditFormData(prev => ({ ...prev, kodeJc: e.target.value.toUpperCase() }))}
                    placeholder={accessMode === 'organik' ? 'JC...' : 'WO...'}
                    className="w-full px-3 py-2 bg-slate-950 border border-slate-700 rounded-lg text-white font-mono uppercase"
                  />
                </div>
              </div>

              {/* Baris 4: Deskripsi Tugas (Bebas Diedit, Opsional) */}
              <div>
                <div className="flex items-center justify-between mb-1">
                  <label className="text-slate-400">Deskripsi Tugas <span className="text-[10px] text-slate-500 font-normal">(Opsional)</span></label>
                  <span className="text-[10px] text-cyan-400 font-mono">Bisa diedit</span>
                </div>
                <input
                  type="text"
                  value={editFormData.taskName}
                  onChange={(e) => setEditFormData(prev => ({ ...prev, taskName: e.target.value }))}
                  placeholder="Ketik deskripsi tugas / pekerjaan (opsional)..."
                  className="w-full px-3 py-2 bg-slate-950 border border-slate-700 rounded-lg text-white font-medium text-xs focus:outline-none focus:border-blue-500"
                />
              </div>

              {/* Baris 5: Jadwal Start & Finish */}
              <div className="grid grid-cols-2 gap-3">
                <div>
                  <label className="block text-slate-400 mb-1">
                    {accessMode === 'organik' ? 'Plan Start' : 'Tanggal Mulai'} <span className="text-rose-400">*</span>
                  </label>
                  <input
                    type="date"
                    value={editFormData.startDate}
                    onChange={(e) => {
                      const newStart = e.target.value;
                      const dcFinish = editDrawingPlanInfo.planFinish;
                      const useDcFinish = Boolean(dcFinish) && (newStart === editDrawingPlanInfo.planStart || !editFormData.jo);
                      const calcFinish = calculatePlanFinish(newStart, editFormData.jo);
                      setEditFormData(prev => ({
                        ...prev,
                        startDate: newStart,
                        endDate: useDcFinish ? dcFinish : (calcFinish || prev.endDate),
                      }));
                    }}
                    required
                    style={{ colorScheme: 'dark' }}
                    className="w-full px-3 py-2 bg-slate-950 border border-slate-700 rounded-lg text-white focus:outline-none cursor-pointer"
                  />
                </div>
                <div>
                  <div className="flex items-center justify-between mb-1">
                    <label className="text-slate-400">
                      {accessMode === 'organik' ? 'Plan Finish' : 'Tanggal Selesai'} <span className="text-rose-400">*</span>
                    </label>
                    {editFormData.jo && editFormData.startDate && (
                      <span className="text-[10px] text-cyan-400 font-mono">Otomatis · Bisa diedit</span>
                    )}
                  </div>
                  <input
                    type="date"
                    value={editFormData.endDate}
                    onChange={(e) => setEditFormData(prev => ({ ...prev, endDate: e.target.value }))}
                    required
                    style={{ colorScheme: 'dark' }}
                    className="w-full px-3 py-2 bg-slate-950 border border-slate-700 rounded-lg text-white focus:outline-none cursor-pointer"
                  />
                </div>
              </div>

              {/* Baris 6: Release Finish (khusus Non-Drawing, menghitung Real JO otomatis 1 hari kerja = 8 jam) */}
              {accessMode === 'organik' && (editFormData.type || 'Drawing').trim().toLowerCase() !== 'drawing' && (
                <div>
                  <div className="flex items-center justify-between mb-1">
                    <label className="text-slate-400">Release Finish <span className="text-[10px] text-teal-400">(1 hari kerja = 8 jam Real JO)</span></label>
                    {editFormData.startDate && editFormData.releaseFinish && (
                      <span className="text-[10px] text-emerald-400 font-mono font-bold">
                        Real JO: {calculateRealJoFromReleaseFinish(editFormData.startDate, editFormData.releaseFinish)}
                      </span>
                    )}
                  </div>
                  <input
                    type="date"
                    value={editFormData.releaseFinish}
                    onChange={(e) => setEditFormData(prev => ({ ...prev, releaseFinish: e.target.value }))}
                    style={{ colorScheme: 'dark' }}
                    className="w-full px-3 py-2 bg-slate-950 border border-teal-700/60 rounded-lg text-white focus:outline-none cursor-pointer"
                  />
                </div>
              )}

              <div className="pt-3 border-t border-slate-800 flex justify-end gap-2">
                <button
                  type="button"
                  onClick={() => setEditingTask(null)}
                  className="px-4 py-2 bg-slate-800 hover:bg-slate-700 text-slate-300 font-semibold rounded-lg cursor-pointer transition"
                >
                  Batal
                </button>
                <button
                  type="submit"
                  className="px-5 py-2 bg-blue-600 hover:bg-blue-500 text-white font-bold rounded-lg cursor-pointer transition shadow-md"
                >
                  Simpan Perubahan
                </button>
              </div>
            </form>
          </div>
        </div>
      )}
      
      {/* MODAL HOLD JOBCARD & ISI SCORE */}
      {excludingTask && (
        <div className="fixed inset-0 z-50 bg-black/75 flex items-center justify-center p-4 backdrop-blur-sm">
          <div className="bg-slate-900 border border-rose-500/40 rounded-2xl w-full max-w-md shadow-2xl overflow-hidden">
            <div className="px-5 py-3.5 border-b border-slate-800 flex items-center justify-between bg-slate-950/60">
              <div className="flex items-center gap-2">
                <span className="w-2.5 h-2.5 rounded-full bg-rose-500" />
                <h3 className="text-sm font-bold text-white">Hold Jobcard &amp; Isi Nilai Score</h3>
              </div>
              <button onClick={() => setExcludingTask(null)} className="text-slate-400 hover:text-white cursor-pointer">
                <X className="w-4 h-4" />
              </button>
            </div>
            <form onSubmit={handleConfirmExclude} className="p-5 space-y-3.5 text-xs">
              <div className="bg-slate-950 border border-slate-800 rounded-lg p-3 space-y-1">
                <div className="text-[11px] font-mono text-amber-300 font-bold">{excludingTask.kodeJc || '(Tanpa Kode Jobcard)'} · {excludingTask.project}</div>
                <div className="text-slate-300">{excludingTask.taskName}</div>
              </div>
              <div>
                <label className="block text-slate-300 font-semibold mb-1.5">Nilai Score / Progress (%) <span className="text-rose-400">*</span></label>
                <input
                  type="number"
                  min={1}
                  max={99}
                  step="0.1"
                  value={excludeScoreInput}
                  onChange={(e) => setExcludeScoreInput(e.target.value)}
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
                  value={excludeCommentInput}
                  onChange={(e) => setExcludeCommentInput(e.target.value)}
                  placeholder="Contoh: Menunggu revisi klien, hold sementara, dll."
                  className="w-full px-3 py-2 bg-slate-950 border border-slate-700 rounded-lg text-white focus:outline-none focus:border-rose-500 resize-none"
                />
              </div>
              <div className="pt-2 border-t border-slate-800 flex justify-end gap-2">
                <button
                  type="button"
                  onClick={() => setExcludingTask(null)}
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

      {/* MODAL PLANNER TELAH DIHAPUS SEPENUHNYA UNTUK KABIRO */}
    </div>
  );
}