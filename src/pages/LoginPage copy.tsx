import React, { useState } from 'react';
import * as XLSX from 'xlsx';
import { KeyRound, ShieldCheck, ArrowRight, Compass } from 'lucide-react';
import { supabase } from '../lib/supabase';
import { UserSession } from '../App';

interface LoginPageProps {
  onLogin: (userData: UserSession) => void;
}

// Admin Rendal dikenali langsung dari NIP
const ADMIN_ACCOUNTS = [
  { nama: 'Dyan Asih Purwanti', nip: '104134283' },
  { nama: 'Hashfi Moch Adam', nip: '105264937' },
];

// Akun yang langsung masuk ke Rekap Absensi Divisi
const REKAP_ACCOUNTS = [
  { nama: 'Pengguna Rekap Absensi', nip: '105265074' },
];

const MASTER_BUCKET = 'master-files';

interface Im4Member {
  nama: string;
  nip: string;
  status: string;
  jabatan: string;
}

// Samakan format NIP (hilangkan spasi dan ".0" dari angka Excel)
const normalizeNip = (v: any): string =>
  String(v ?? '').trim().replace(/\s+/g, '').replace(/\.0+$/, '');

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

async function loadIm4Workbook(): Promise<XLSX.WorkBook | null> {
  try {
    const { data, error } = await supabase.storage.from(MASTER_BUCKET).download('im4.xlsx');
    if (!error && data) return XLSX.read(await data.arrayBuffer(), { type: 'array' });
  } catch { /* lanjut ke cadangan */ }

  const allGlob = { ...excelGlobUrls, ...parentExcelGlobUrls };
  const globIm4Url = Object.entries(allGlob).find(([k]) => {
    const lk = k.toLowerCase();
    return lk.includes('im4') || lk.includes('drawing') || lk.includes('akses');
  })?.[1];

  const candidateUrls = [
    globIm4Url,
    '/AKSES AKUN IM4 UNTUK MENU DRAWING CONTROL (1).xlsx',
    './AKSES AKUN IM4 UNTUK MENU DRAWING CONTROL (1).xlsx',
    '/AKSES_AKUN_IM4_UNTUK_MENU_DRAWING_CONTROL_(1).xlsx',
    './AKSES_AKUN_IM4_UNTUK_MENU_DRAWING_CONTROL_(1).xlsx',
  ].filter(Boolean) as string[];

  for (const p of candidateUrls) {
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

// Baca master IM4: nama, NIP, status, jabatan
function parseMembers(wb: XLSX.WorkBook | null): Im4Member[] {
  const out: Im4Member[] = [];
  if (!wb) return out;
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
    if (headerIdx === -1) return out;
    const headers = rows[headerIdx].map(v => String(v).trim().toLowerCase());
    const namaCol = headers.findIndex(h => h === 'nama');
    const nipCol = headers.findIndex(h => h === 'nip');
    const statusCol = headers.findIndex(h => h === 'status');
    const jabatanCol = headers.findIndex(h => h.includes('jabatan'));
    if (namaCol === -1 || nipCol === -1) return out;
    for (let r = headerIdx + 1; r < rows.length; r++) {
      const row = rows[r]; if (!row) continue;
      const nama = String(row[namaCol] || '').trim();
      const nip = normalizeNip(row[nipCol]);
      if (!nama || nama.toLowerCase() === 'nan' || !nip) continue;
      out.push({
        nama,
        nip,
        status: statusCol !== -1 ? String(row[statusCol] || '').trim() : '',
        jabatan: jabatanCol !== -1 ? String(row[jabatanCol] || '').trim() : '',
      });
    }
  } catch { /* abaikan */ }
  return out;
}

// Aturan peran dari data IM4 (ubah di sini bila aturan akses berubah):
// - status Outsourcing / ALIH DAYA                -> outsourcing
// - jabatan Kepala Divisi / Kadep / Kepala Dept   -> admin (sama seperti Rendal & Admin)
// - jabatan Kepala Biro / Kabiro                  -> kabiro
// - anggota organik lainnya (PKWTT / PKWT)        -> viewer (hanya View, tidak bisa edit)
function roleFromMember(m: Im4Member): 'admin' | 'kabiro' | 'outsourcing' | 'viewer' | null {
  const status = m.status.toLowerCase();
  const jabatan = m.jabatan.toLowerCase();
  if (status.includes('outsourcing') || status.includes('alih daya')) return 'outsourcing';
  if (
    jabatan.includes('kepala divisi') ||
    jabatan.includes('kadiv') ||
    jabatan.includes('kepala departemen') ||
    jabatan.includes('kadep')
  ) {
    return 'admin';
  }
  if (jabatan.includes('kepala biro') || jabatan.includes('kabiro')) return 'kabiro';
  return 'viewer';
}

export default function LoginPage({ onLogin }: LoginPageProps) {
  const [nip, setNip] = useState('');
  const [error, setError] = useState('');
  const [isLoading, setIsLoading] = useState(false);

  const handleLoginSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    const cleanNip = normalizeNip(nip);
    if (!cleanNip) {
      setError('NIP wajib diisi!');
      return;
    }

    // Admin: langsung dikenali dari NIP
    const admin = ADMIN_ACCOUNTS.find(a => a.nip === cleanNip);
    if (admin) {
      onLogin({ nama: admin.nama, nip: cleanNip, role: 'admin' });
      return;
    }

    // Rekap: langsung dikenali dari NIP, tidak perlu cek master IM4
    const rekap = REKAP_ACCOUNTS.find(a => a.nip === cleanNip);
    if (rekap) {
      onLogin({ nama: rekap.nama, nip: cleanNip, role: 'rekap' });
      return;
    }

    // Kabiro / Outsourcing: dicari di master IM4 lewat NIP
    setIsLoading(true);
    try {
      const members = parseMembers(await loadIm4Workbook());
      if (members.length === 0) {
        setError('Master personel (IM4) belum termuat. Hubungi admin Rendal.');
        return;
      }
      const member = members.find(m => m.nip === cleanNip);
      if (!member) {
        setError('Login gagal: NIP tidak terdaftar.');
        return;
      }
      const role = roleFromMember(member);
      if (!role) {
        setError('Login gagal: NIP ini tidak memiliki akses.');
        return;
      }
      onLogin({ nama: member.nama, nip: cleanNip, role });
    } catch {
      setError('Terjadi kesalahan saat memuat data. Coba lagi.');
    } finally {
      setIsLoading(false);
    }
  };

  return (
    <div className="min-h-screen bg-[#0b111e] text-slate-100 flex flex-col font-sans">
      <header className="w-full px-5 sm:px-8 h-16 border-b border-slate-800/90 bg-[#0b111e] flex items-center justify-between">
        <div className="flex items-center gap-3">
          <div className="w-8 h-8 bg-amber-400 text-[#0b111e] flex items-center justify-center">
            <Compass className="w-4 h-4" />
          </div>
          <span className="font-semibold text-sm text-white tracking-tight">DIVISI DESAIN</span>
        </div>
        <span className="font-mono text-[11px] tracking-widest text-slate-500">Team Improvement Desain</span>
      </header>

      <div className="flex-1 grid lg:grid-cols-[1fr_480px] items-stretch">
        <section className="hidden lg:flex border-r border-slate-800 p-12 xl:p-20 flex-col justify-between relative overflow-hidden">
          <span className="text-[11px] uppercase tracking-[0.2em] text-amber-400 font-mono">Login page</span>
          <div className="relative z-10">
            <div className="text-[clamp(5rem,10vw,10rem)] leading-[.82] tracking-[-0.08em] font-semibold text-white">Divisi Desain<br /><span className="text-amber-400">TUNTAS</span></div>
          </div>
          <div className="flex justify-between items-end text-xs text-slate-500"><span>© 2026 Divisi Desain | Internal Management System. All Rights Reserved.</span><span className="font-mono"> </span></div>
          <div className="absolute right-[-8rem] bottom-[-10rem] text-[34rem] leading-none font-black text-slate-900/70 select-none">D</div>
        </section>

        <div className="flex items-center justify-center p-5 sm:p-8">
        <div className="w-full max-w-sm bg-[#111927] border border-slate-800 p-6 sm:p-8 space-y-7 shadow-2xl">
          <div className="border-b border-slate-800 pb-5"><p className="text-[10px] uppercase tracking-[0.18em] text-amber-400 font-mono mb-3">Secure access</p><h1 className="text-2xl font-semibold tracking-tight text-white">Masuk Sistem</h1><p className="text-xs text-slate-500 mt-2">Gunakan kredensial terdaftar untuk melanjutkan.</p></div>

          {error && (
            <div className="p-3 bg-rose-500/10 border border-rose-500/25 rounded-lg text-rose-300 text-xs">
              {error}
            </div>
          )}

          <form onSubmit={handleLoginSubmit} className="space-y-4">
            <div>
              <label className="block text-xs font-medium text-slate-400 mb-1.5">NIP</label>
              <div className="relative">
                <input
                  type="text"
                  inputMode="numeric"
                  value={nip}
                  onChange={(e) => { setNip(e.target.value); setError(''); }}
                  placeholder="Masukkan NIP"
                  required
                  autoFocus
                  className="w-full px-3.5 py-2.5 pl-9 bg-slate-950 border border-slate-700 rounded-lg text-sm text-white font-mono placeholder:font-sans placeholder:text-slate-500 focus:outline-none focus:border-blue-500 transition"
                />
                <KeyRound className="w-4 h-4 text-slate-500 absolute left-3 top-3" />
              </div>
            </div>

            <button
              type="submit"
              disabled={isLoading}
              className="w-full py-2.5 px-4 bg-blue-600 hover:bg-blue-500 disabled:opacity-60 disabled:cursor-wait text-white text-xs font-semibold rounded-lg transition cursor-pointer flex items-center justify-center gap-2"
            >
              <span>{isLoading ? 'Memproses...' : 'Masuk'}</span>
              {!isLoading && <ArrowRight className="w-3.5 h-3.5" />}
            </button>
          </form>
        </div>
        </div>
      </div>
    </div>
  );
}
