import { useEffect, useState } from 'react';
import { Moon, Sun } from 'lucide-react';
import './index.css';
import { pullSharedStore } from './lib/sharedStore';
import LoginPage from './pages/LoginPage';
import RendalPage from './pages/RendalPage';
import KabiroPage from './pages/KabiroPage';
import OutsourcingPage from './pages/OutsourcingPage';
import KpiDashboardPage from './pages/KpiDashboardPage';

export interface UserSession {
  nama: string;
  nip: string;
  role: 'kabiro' | 'outsourcing' | 'admin' | 'rekap' | 'viewer';
}

const SESSION_STORAGE_KEY = 'kpi_active_session_v1';
const THEME_STORAGE_KEY = 'kpi_theme_v1';

function ThemeToggle({ theme, onToggle }: { theme: 'dark' | 'light'; onToggle: () => void }) {
  return (
    <button type="button" onClick={onToggle}
      aria-label={theme === 'dark' ? 'Aktifkan mode terang' : 'Aktifkan mode gelap'}
      title={theme === 'dark' ? 'Mode terang' : 'Mode gelap'}
      className="theme-toggle fixed bottom-5 right-5 z-[100] h-11 w-11 flex items-center justify-center border border-slate-700 bg-slate-800 text-amber-300 hover:bg-slate-700 cursor-pointer transition">
      {theme === 'dark' ? <Sun className="w-4 h-4" aria-hidden="true" /> : <Moon className="w-4 h-4" aria-hidden="true" />}
    </button>
  );
}


export default function App() {
  const [theme, setTheme] = useState<'dark' | 'light'>(() => {
    try { return sessionStorage.getItem(THEME_STORAGE_KEY) === 'light' ? 'light' : 'dark'; } catch { return 'dark'; }
  });
  const toggleTheme = () => setTheme(current => {
    const next = current === 'dark' ? 'light' : 'dark';
    try { sessionStorage.setItem(THEME_STORAGE_KEY, next); } catch {}
    return next;
  });
  const themed = (page: JSX.Element) => <div className={theme}>{page}<ThemeToggle theme={theme} onToggle={toggleTheme} /></div>;
  const [session, setSession] = useState<UserSession | null>(() => {
    try {
      const saved = sessionStorage.getItem(SESSION_STORAGE_KEY);
      const parsed = saved ? JSON.parse(saved) as Partial<UserSession> : null;
      const validRoles: UserSession['role'][] = ['kabiro', 'outsourcing', 'admin', 'rekap', 'viewer'];
      return parsed && typeof parsed.nama === 'string' && typeof parsed.nip === 'string' && validRoles.includes(parsed.role as UserSession['role'])
        ? parsed as UserSession
        : null;
    } catch {
      return null;
    }
  });

  // Tarik data bersama dari Supabase saat aplikasi dibuka, agar semua pengguna melihat data yang sama
  useEffect(() => { void pullSharedStore(); }, []);

  const handleSetSession = (userData: UserSession | null) => {
    setSession(userData);
    try {
      if (userData) sessionStorage.setItem(SESSION_STORAGE_KEY, JSON.stringify(userData));
      else sessionStorage.removeItem(SESSION_STORAGE_KEY);
    } catch {}
  };

  // 1. Jika belum login, arahkan ke halaman login
  if (!session) {
    return themed(<LoginPage onLogin={(userData) => handleSetSession(userData)} />);
  }

  // 2. Jika login sebagai Admin (Rendal), buka RendalPage (Akses Penuh: Upload Excel, Planner, dll)
  if (session.role === 'admin') {
    return themed(<RendalPage user={session} onLogout={() => handleSetSession(null)} />);
  }

  // 3. Jika login sebagai Kabiro, buka KabiroPage (Hanya bisa lihat anggota & isi form, TIDAK bisa upload atau approve planner)
  if (session.role === 'kabiro') {
    return themed(<KabiroPage user={session} onLogout={() => handleSetSession(null)} />);
  }

  // 4. Jika login sebagai Outsourcing, buka OutsourcingPage (Khusus untuk mengisi Timesheet dari Work Order)
  if (session.role === 'outsourcing') {
    return themed(<OutsourcingPage user={session} onLogout={() => handleSetSession(null)} />); 
  }

  // 5. Jika login sebagai anggota lain (viewer), buka KpiDashboardPage dalam mode hanya lihat (tanpa hak edit)
  if (session.role === 'viewer') {
    return themed(<KpiDashboardPage user={session} onLogout={() => handleSetSession(null)} />);
  }

    // 2b. Role rekap: langsung ke Rekap Absensi Divisi (ditangani di RendalPage)
  if (session.role === 'rekap') {
    return <RendalPage user={session} onLogout={() => handleSetSession(null)} />;
  }

  // Fallback jika role tidak dikenali
  return null;
}