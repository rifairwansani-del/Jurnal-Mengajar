import React, { useState } from 'react';
import {
  LayoutDashboard,
  ClipboardList,
  CalendarClock,
  GraduationCap,
  Users,
  UserCheck,
  Printer,
  ShieldCheck,
  Settings,
  Menu,
  X,
  LogOut,
  BookOpenCheck,
  Plus,
  UserCog,
} from 'lucide-react';
import { MenuId, SemesterType, SessionState, SystemSettings } from '../types';
import { getNextAcademicYearSuggestion } from '../utils/portalHelpers';
import { getRoleCapabilities } from '../utils/rolePermissions';
import { PORTAL_THEMES } from '../utils/themeConfig';
import { FormModal } from './FormModal';

interface LayoutProps {
  activeMenu: MenuId;
  onSelectMenu: (menu: MenuId) => void;
  settings: SystemSettings;
  session: SessionState;
  availableAcademicYears?: string[];
  onChangePeriod: (academicYear: string, semester: SemesterType) => void;
  onCreateYearAndPull?: (academicYear: string, semester: SemesterType) => void;
  onOpenSelfProfile?: () => void;
  onLogout: () => void;
  children: React.ReactNode;
}

export const NAV_ITEMS: { id: MenuId; label: string; icon: React.ComponentType<{ className?: string }> }[] = [
  { id: 'dashboard', label: 'Dashboard Analitik', icon: LayoutDashboard },
  { id: 'journal', label: 'Jurnal & Absensi', icon: ClipboardList },
  { id: 'schedule', label: 'Jadwal Guru Mengajar', icon: CalendarClock },
  { id: 'grades', label: 'Input & Matriks Nilai', icon: GraduationCap },
  { id: 'students', label: 'Data Siswa', icon: Users },
  { id: 'teachers', label: 'Data Guru', icon: UserCheck },
  { id: 'reports', label: 'Cetak Laporan Resmi', icon: Printer },
  { id: 'accounts', label: 'Manajemen Akun', icon: ShieldCheck },
  { id: 'settings', label: 'Pengaturan Sistem', icon: Settings },
];

export function Layout({
  activeMenu,
  onSelectMenu,
  settings,
  session,
  availableAcademicYears,
  onChangePeriod,
  onCreateYearAndPull,
  onOpenSelfProfile,
  onLogout,
  children,
}: LayoutProps) {
  const [drawerOpen, setDrawerOpen] = useState(false);
  const [newYearModalOpen, setNewYearModalOpen] = useState(false);
  const [newYearInput, setNewYearInput] = useState('');
  const [newYearSemester, setNewYearSemester] = useState<SemesterType>('Ganjil');

  const caps = React.useMemo(
    () => getRoleCapabilities(session.userRole, session.email),
    [session.userRole, session.email]
  );

  const visibleNavItems = React.useMemo(
    () => NAV_ITEMS.filter((item) => caps.allowedMenus.includes(item.id)),
    [caps.allowedMenus]
  );

  const yearOptions = React.useMemo(() => {
    const set = new Set(settings.masterAcademicYears);
    if (session.academicYear) set.add(session.academicYear);
    (availableAcademicYears || []).forEach((yr) => {
      if (yr) set.add(yr);
    });
    return Array.from(set).filter(Boolean).sort();
  }, [settings.masterAcademicYears, session.academicYear, availableAcademicYears]);

  const handleOpenNewYearModal = () => {
    if (!caps.canSwitchGlobalPeriod) return;
    setNewYearInput(getNextAcademicYearSuggestion(yearOptions));
    setNewYearSemester('Ganjil');
    setNewYearModalOpen(true);
  };

  const handleConfirmNewYear = (e: React.FormEvent) => {
    e.preventDefault();
    if (!caps.canSwitchGlobalPeriod) return;
    const cleaned = newYearInput.trim();
    if (!cleaned) return;
    onChangePeriod(cleaned, newYearSemester);
    setNewYearModalOpen(false);
  };

  const handleConfirmNewYearAndPull = () => {
    if (!caps.canSwitchGlobalPeriod || !onCreateYearAndPull) return;
    const cleaned = newYearInput.trim();
    if (!cleaned) return;
    onCreateYearAndPull(cleaned, newYearSemester);
    setNewYearModalOpen(false);
  };

  const theme = PORTAL_THEMES[settings.themeId] || PORTAL_THEMES['slate-indigo'];
  const currentNav = visibleNavItems.find((item) => item.id === activeMenu) || visibleNavItems[0];

  const handleNavClick = (id: MenuId) => {
    if (!caps.allowedMenus.includes(id)) return;
    onSelectMenu(id);
    setDrawerOpen(false);
  };

  return (
    <div
      className={`min-h-screen flex print:block print:min-h-0 ${theme.canvasBg} ${
        theme.isDark ? 'theme-dark text-slate-100' : 'text-slate-900'
      }`}
    >
      {/* Mobile backdrop */}
      {drawerOpen && (
        <div
          className="no-print fixed inset-0 z-40 bg-slate-950/60 backdrop-blur-xs lg:hidden"
          onClick={() => setDrawerOpen(false)}
          aria-hidden="true"
        />
      )}

      {/* Fixed Sidebar (Desktop) & Slide-Drawer (Mobile) */}
      <aside
        className={`no-print fixed inset-y-0 left-0 z-50 w-64 ${theme.sidebarBg} text-slate-100 flex flex-col transition-transform duration-200 ease-out lg:translate-x-0 ${
          drawerOpen ? 'translate-x-0' : '-translate-x-full'
        }`}
      >
        <div className={`h-16 px-4 flex items-center justify-between border-b ${theme.sidebarBorder} shrink-0`}>
          <div className="flex items-center gap-2.5 min-w-0">
            {settings.identity?.sidebarLogo ? (
              <img
                src={settings.identity.sidebarLogo}
                alt="Logo Portal"
                className="w-9 h-9 rounded-lg object-contain bg-white/95 p-0.5 shrink-0"
              />
            ) : (
              <div className={`w-9 h-9 rounded-lg ${theme.accentBg} flex items-center justify-center shrink-0`}>
                <BookOpenCheck className="w-4 h-4 text-white" />
              </div>
            )}
            <div className="min-w-0">
              <span className="block text-sm font-bold tracking-tight text-white truncate">
                {settings.identity?.sidebarTitle || 'Portal E-Guru v10.2'}
              </span>
              {settings.identity?.sidebarSubtitle && (
                <span className="block text-[11px] text-slate-400 truncate">
                  {settings.identity.sidebarSubtitle}
                </span>
              )}
            </div>
          </div>
          <button
            type="button"
            onClick={() => setDrawerOpen(false)}
            className="lg:hidden p-1.5 rounded-lg text-slate-400 hover:text-white hover:bg-white/10"
            aria-label="Tutup menu navigasi"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        <nav className="flex-1 px-3 py-4 space-y-1 overflow-y-auto" aria-label="Navigasi utama">
          {visibleNavItems.map((item) => {
            const Icon = item.icon;
            const isActive = activeMenu === item.id;
            return (
              <button
                key={item.id}
                type="button"
                onClick={() => handleNavClick(item.id)}
                className={`w-full flex items-center gap-3 px-3.5 py-2.5 rounded-lg text-sm font-medium transition-colors whitespace-nowrap ${
                  isActive
                    ? theme.sidebarActiveBg
                    : 'text-slate-300 hover:text-white hover:bg-white/10'
                }`}
              >
                <Icon className={`w-4 h-4 shrink-0 ${isActive ? 'text-white' : 'text-slate-400'}`} />
                <span className="truncate">{item.label}</span>
              </button>
            );
          })}
        </nav>

        <div className={`p-4 border-t ${theme.sidebarBorder} space-y-2.5 shrink-0`}>
          <div className="px-2">
            <div className="flex items-center justify-between gap-2">
              <p className="text-xs font-semibold text-white truncate">
                {session.userName || settings.teacherName}
              </p>
              <span
                className={`shrink-0 px-2 py-0.5 rounded-full text-[10px] font-semibold border ${caps.badgeClass}`}
              >
                {caps.role}
              </span>
            </div>
            <p className="text-[11px] text-slate-400 truncate mt-1">
              {caps.roleTitle} · {settings.schoolName}
            </p>
          </div>
          {onOpenSelfProfile && !caps.isAdmin && (
            <button
              type="button"
              onClick={() => {
                onOpenSelfProfile();
                setDrawerOpen(false);
              }}
              className="w-full flex items-center justify-center gap-2 px-3 py-2 rounded-lg text-xs font-medium text-indigo-100 bg-indigo-500/20 border border-indigo-400/30 hover:bg-indigo-500/30 transition-colors whitespace-nowrap"
            >
              <UserCog className="w-3.5 h-3.5" />
              Profil &amp; TTD Saya
            </button>
          )}
          <button
            type="button"
            onClick={onLogout}
            className="w-full flex items-center justify-center gap-2 px-3 py-2 rounded-lg text-xs font-medium text-slate-300 bg-white/10 hover:bg-white/20 hover:text-white transition-colors whitespace-nowrap"
          >
            <LogOut className="w-3.5 h-3.5" />
            Keluar Sesi
          </button>
        </div>
      </aside>

      {/* Main Content Area */}
      <div className="flex-1 lg:pl-64 print:pl-0 print:block print:w-full flex flex-col min-w-0">
        {/* Top Bar */}
        <header className="no-print sticky top-0 z-30 h-14 bg-white/95 backdrop-blur-xs border-b border-slate-200 px-4 sm:px-6 flex items-center justify-between gap-4">
          <div className="flex items-center gap-2.5 min-w-0">
            <button
              type="button"
              onClick={() => setDrawerOpen(true)}
              className="lg:hidden p-2 -ml-2 rounded-lg text-slate-600 hover:text-slate-900 hover:bg-slate-100"
              aria-label="Buka menu navigasi"
            >
              <Menu className="w-5 h-5" />
            </button>
            <h1 className="text-sm sm:text-base font-bold text-slate-900 truncate">
              {currentNav?.label}
            </h1>
            <span className="hidden sm:inline-flex items-center px-2 py-0.5 rounded-md text-[11px] font-semibold bg-slate-100 text-slate-700 border border-slate-200 shrink-0">
              {caps.role}
              {caps.isReadOnlyMonitor ? ' · Baca-Saja' : ''}
            </span>
          </div>

          <div className="flex items-center gap-1.5 sm:gap-3 text-xs text-slate-600 shrink-0">
            <div
              className="flex items-center gap-1 sm:gap-1.5 bg-slate-50 border border-slate-200 rounded-lg px-1.5 sm:px-2 py-1"
              title={
                caps.canSwitchGlobalPeriod
                  ? 'Mengubah periode aktif sekolah secara global'
                  : 'Filter periode tampilan aktif untuk sesi Anda'
              }
            >
              <span className="hidden md:inline text-[11px] font-semibold text-slate-500">TA</span>
              <select
                aria-label="Tahun Ajaran Aktif"
                value={session.academicYear}
                onChange={(e) => {
                  if (e.target.value === '__ADD_NEW_YEAR__') {
                    handleOpenNewYearModal();
                    return;
                  }
                  onChangePeriod(e.target.value, session.semester);
                }}
                className="bg-transparent text-[11px] sm:text-xs font-semibold text-slate-800 focus:outline-none cursor-pointer"
              >
                {yearOptions.map((yr) => (
                  <option key={yr} value={yr}>
                    {yr}
                  </option>
                ))}
                {caps.canSwitchGlobalPeriod && (
                  <option value="__ADD_NEW_YEAR__">+ Tahun Ajaran Baru...</option>
                )}
              </select>
              <span className="text-slate-300">·</span>
              <select
                aria-label="Semester Aktif"
                value={session.semester}
                onChange={(e) =>
                  onChangePeriod(session.academicYear, e.target.value as SemesterType)
                }
                className="bg-transparent text-[11px] sm:text-xs font-semibold text-slate-800 focus:outline-none cursor-pointer"
              >
                <option value="Ganjil">Ganjil</option>
                <option value="Genap">Genap</option>
              </select>
            </div>
            <button
              type="button"
              onClick={onLogout}
              className="lg:hidden px-2.5 py-1.5 rounded-lg border border-slate-200 text-slate-700 hover:bg-slate-50 font-medium whitespace-nowrap shrink-0"
            >
              Keluar
            </button>
          </div>
        </header>

        <main className="flex-1 p-4 sm:p-6 lg:p-8 print:p-0 print:max-w-none max-w-[1440px] w-full mx-auto">
          {children}
        </main>
      </div>

      <FormModal
        open={newYearModalOpen}
        title="Buka Tahun Ajaran / Semester Baru"
        subtitle="Membuka periode baru dalam keadaan kosong tanpa menimpa data arsip sebelumnya. Setelah aktif, Anda dapat menarik data siswa, guru, mapel, atau jadwal dari periode lama."
        maxWidthClass="max-w-lg"
        onClose={() => setNewYearModalOpen(false)}
      >
        <form onSubmit={handleConfirmNewYear} className="p-5 space-y-4">
          <div>
            <label htmlFor="layout-new-year" className="block text-xs font-semibold text-slate-700 mb-1.5">
              Tahun Ajaran Baru
            </label>
            <input
              id="layout-new-year"
              type="text"
              value={newYearInput}
              onChange={(e) => setNewYearInput(e.target.value)}
              placeholder="Contoh: 2026/2027"
              required
              className="w-full px-3 py-2 text-sm border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600"
            />
          </div>
          <div>
            <label htmlFor="layout-new-sem" className="block text-xs font-semibold text-slate-700 mb-1.5">
              Semester Awal
            </label>
            <select
              id="layout-new-sem"
              value={newYearSemester}
              onChange={(e) => setNewYearSemester(e.target.value as SemesterType)}
              className="w-full px-3 py-2 text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
            >
              <option value="Ganjil">Ganjil</option>
              <option value="Genap">Genap</option>
            </select>
          </div>
          <div className="flex flex-wrap justify-end gap-2 pt-2">
            <button
              type="button"
              onClick={() => setNewYearModalOpen(false)}
              className="px-3.5 py-2 rounded-lg border border-slate-200 text-xs font-semibold text-slate-700 hover:bg-slate-50"
            >
              Batal
            </button>
            <button
              type="submit"
              className="px-3.5 py-2 rounded-lg border border-indigo-200 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 text-xs font-semibold inline-flex items-center gap-1.5"
            >
              <Plus className="w-3.5 h-3.5" />
              Mulai Baru (Kosong)
            </button>
            {onCreateYearAndPull && (
              <button
                type="button"
                onClick={handleConfirmNewYearAndPull}
                disabled={!newYearInput.trim()}
                className="px-4 py-2 rounded-lg bg-indigo-600 hover:bg-indigo-700 disabled:bg-indigo-300 text-white text-xs font-semibold inline-flex items-center gap-1.5"
              >
                <Plus className="w-3.5 h-3.5" />
                Aktifkan &amp; Tarik Data Lama
              </button>
            )}
          </div>
        </form>
      </FormModal>
    </div>
  );
}
