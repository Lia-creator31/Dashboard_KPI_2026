import { useState } from 'react';
import { Moon, Sun } from 'lucide-react';
import './index.css';

const THEME_STORAGE_KEY = 'kpi_theme_v1';

function ThemeToggle({ theme, onToggle }: { theme: 'dark' | 'light'; onToggle: () => void }) {
  return (
    <button type="button" onClick={onToggle} aria-label={theme === 'dark' ? 'Aktifkan mode terang' : 'Aktifkan mode gelap'}
      title={theme === 'dark' ? 'Mode terang' : 'Mode gelap'}
      className="theme-toggle fixed bottom-5 right-5 z-[100] h-11 w-11 flex items-center justify-center border border-slate-700 bg-slate-800 text-amber-300 hover:bg-slate-700 cursor-pointer transition">
      {theme === 'dark' ? <Sun className="w-4 h-4" aria-hidden="true" /> : <Moon className="w-4 h-4" aria-hidden="true" />}
    </button>
  );
}
import LoginPage from './pages/LoginPage';
import RendalPage from './pages/RendalPage';
import KabiroPage from './pages/KabiroPage';
import OutsourcingPage from './pages/OutsourcingPage';

export interface UserSession {
  nama: string;
  nip: string;
  role: 'kabiro' | 'outsourcing' | 'admin' | 'rekap';
}

const SESSION_STORAGE_KEY = 'kpi_active_session_v1';

export default function App() {
  const [theme, setTheme] = useState<'dark' | 'light'>(() => {
    try { return sessionStorage.getItem(THEME_STORAGE_KEY) === 'light' ? 'light' : 'dark'; } catch { return 'dark'; }
  });
  const toggleTheme = () => setTheme((current) => {
    const next = current === 'dark' ? 'light' : 'dark';
    try { sessionStorage.setItem(THEME_STORAGE_KEY, next); } catch {}
    return next;
  });
  const [session, setSession] = useState<UserSession | null>(() => {
    try {
      const saved = sessionStorage.getItem(SESSION_STORAGE_KEY);
      return saved ? (JSON.parse(saved) as UserSession) : null;
    } catch {
      return null;
    }
  });

  const handleSetSession = (userData: UserSession | null) => {
    setSession(userData);
    try {
      if (userData) sessionStorage.setItem(SESSION_STORAGE_KEY, JSON.stringify(userData));
      else sessionStorage.removeItem(SESSION_STORAGE_KEY);
    } catch {}
  };

  // 1. Jika belum login, arahkan ke halaman login
  if (!session) {
    return <div className={theme}><LoginPage onLogin={(userData) => handleSetSession(userData)} /><ThemeToggle theme={theme} onToggle={toggleTheme} /></div>;
  }

  // 2. Jika login sebagai Admin (Rendal), buka RendalPage (Akses Penuh: Upload Excel, Planner, dll)
  if (session.role === 'admin') {
    return <div className={theme}><RendalPage user={session} onLogout={() => handleSetSession(null)} /><ThemeToggle theme={theme} onToggle={toggleTheme} /></div>;
  }

  // 3. Jika login sebagai Kabiro, buka KabiroPage (Hanya bisa lihat anggota & isi form, TIDAK bisa upload atau approve planner)
  if (session.role === 'kabiro') {
    return <div className={theme}><KabiroPage user={session} onLogout={() => handleSetSession(null)} /><ThemeToggle theme={theme} onToggle={toggleTheme} /></div>;
  }

  // 4. Jika login sebagai Outsourcing, buka OutsourcingPage (Khusus untuk mengisi Timesheet dari Work Order)
  if (session.role === 'outsourcing') {
    return <div className={theme}><OutsourcingPage user={session} onLogout={() => handleSetSession(null)} /><ThemeToggle theme={theme} onToggle={toggleTheme} /></div>;
  }

    // 2b. Role rekap: langsung ke Rekap Absensi Divisi (ditangani di RendalPage)
  if (session.role === 'rekap') {
    return <div className={theme}><RendalPage user={session} onLogout={() => handleSetSession(null)} /><ThemeToggle theme={theme} onToggle={toggleTheme} /></div>;
  }

  // Fallback jika role tidak dikenali
  return null;
}