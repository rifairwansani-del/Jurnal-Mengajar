import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  ArrowRight,
  Bell,
  BookOpenCheck,
  CalendarClock,
  ClipboardList,
  GraduationCap,
  LayoutDashboard,
  LogOut,
  Menu,
  Plus,
  Printer,
  RefreshCw,
  Search,
  Settings,
  ShieldCheck,
  Sparkles,
  User,
  UserCheck,
  UserCog,
  Users,
  X,
} from 'lucide-react';
import {
  MenuId,
  PortalDatabase,
  SemesterType,
  SessionState,
  SystemSettings,
} from '../types';
import {
  ACADEMIC_EVENT_CATEGORY_META,
  getNextAcademicYearSuggestion,
  getPeriodScopedDatabase,
  getTodayISO,
  isHolidayDate,
  isPlannedJournal,
} from '../utils/portalHelpers';
import { getRoleCapabilities, resolveUserRoleScope } from '../utils/rolePermissions';
import { PORTAL_THEMES } from '../utils/themeConfig';
import { FormModal } from './FormModal';
import { PWAInstallButton } from './PWAComponents';

interface LayoutProps {
  activeMenu: MenuId;
  onSelectMenu: (menu: MenuId) => void;
  settings: SystemSettings;
  session: SessionState;
  db?: PortalDatabase;
  availableAcademicYears?: string[];
  onChangePeriod: (academicYear: string, semester: SemesterType) => void;
  onCreateYearAndPull?: (academicYear: string, semester: SemesterType) => void;
  onOpenPeriodTransfer?: () => void;
  onOpenSelfProfile?: () => void;
  syncing?: boolean;
  lastSyncedAt?: string | null;
  onSyncNow?: () => void;
  onLogout: () => void;
  children: React.ReactNode;
}

const SIDEBAR_PLANT_ASSET = '/src/assets/images/sidebar_plant_card_1796173867048.jpg';

export const NAV_ITEMS: {
  id: MenuId;
  label: string;
  shortLabel: string;
  icon: React.ComponentType<{ className?: string }>;
  iconTileClass: string;
  iconColorClass: string;
}[] = [
  {
    id: 'dashboard',
    label: 'Dashboard Analitik',
    shortLabel: 'Dashboard',
    icon: LayoutDashboard,
    iconTileClass: 'bg-indigo-100/90',
    iconColorClass: 'text-indigo-600',
  },
  {
    id: 'journal',
    label: 'Jurnal & Absensi',
    shortLabel: 'Jurnal & Absensi',
    icon: ClipboardList,
    iconTileClass: 'bg-violet-100/90',
    iconColorClass: 'text-violet-600',
  },
  {
    id: 'schedule',
    label: 'Jadwal Guru Mengajar',
    shortLabel: 'Jadwal Mengajar',
    icon: CalendarClock,
    iconTileClass: 'bg-rose-100/90',
    iconColorClass: 'text-rose-500',
  },
  {
    id: 'grades',
    label: 'Input & Matriks Nilai',
    shortLabel: 'Nilai & Matriks',
    icon: GraduationCap,
    iconTileClass: 'bg-sky-100/90',
    iconColorClass: 'text-sky-600',
  },
  {
    id: 'students',
    label: 'Data Siswa',
    shortLabel: 'Data Siswa',
    icon: Users,
    iconTileClass: 'bg-emerald-100/90',
    iconColorClass: 'text-emerald-600',
  },
  {
    id: 'teachers',
    label: 'Data Guru',
    shortLabel: 'Data Guru',
    icon: UserCheck,
    iconTileClass: 'bg-amber-100/90',
    iconColorClass: 'text-amber-600',
  },
  {
    id: 'reports',
    label: 'Cetak Laporan Resmi',
    shortLabel: 'Cetak Laporan',
    icon: Printer,
    iconTileClass: 'bg-purple-100/90',
    iconColorClass: 'text-purple-600',
  },
  {
    id: 'accounts',
    label: 'Manajemen Akun',
    shortLabel: 'Manajemen Akun',
    icon: ShieldCheck,
    iconTileClass: 'bg-cyan-100/90',
    iconColorClass: 'text-cyan-600',
  },
  {
    id: 'settings',
    label: 'Pengaturan Sistem',
    shortLabel: 'Pengaturan',
    icon: Settings,
    iconTileClass: 'bg-slate-200/80',
    iconColorClass: 'text-slate-600',
  },
];

function getIndonesianTodayName(): string {
  const days = ['Minggu', 'Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu'];
  return days[new Date().getDay()] || 'Senin';
}

export function Layout({
  activeMenu,
  onSelectMenu,
  settings,
  session,
  db,
  availableAcademicYears,
  onChangePeriod,
  onCreateYearAndPull,
  onOpenPeriodTransfer,
  onOpenSelfProfile,
  syncing = false,
  lastSyncedAt,
  onSyncNow,
  onLogout,
  children,
}: LayoutProps) {
  const [drawerOpen, setDrawerOpen] = useState(false);
  const [newYearModalOpen, setNewYearModalOpen] = useState(false);
  const [newYearInput, setNewYearInput] = useState('');
  const [newYearSemester, setNewYearSemester] = useState<SemesterType>('Ganjil');
  const [searchQuery, setSearchQuery] = useState('');
  const [searchFocused, setSearchFocused] = useState(false);
  const [mobileSearchOpen, setMobileSearchOpen] = useState(false);
  const [notifOpen, setNotifOpen] = useState(false);
  const [profileMenuOpen, setProfileMenuOpen] = useState(false);
  const [plantImgFailed, setPlantImgFailed] = useState(false);

  const searchRef = useRef<HTMLDivElement | null>(null);
  const mobileSearchRef = useRef<HTMLDivElement | null>(null);
  const notifRef = useRef<HTMLDivElement | null>(null);
  const profileRef = useRef<HTMLDivElement | null>(null);

  const caps = React.useMemo(
    () => getRoleCapabilities(session.userRole, session.email),
    [session.userRole, session.email]
  );

  const visibleNavItems = React.useMemo(
    () => NAV_ITEMS.filter((item) => caps.allowedMenus.includes(item.id)),
    [caps.allowedMenus]
  );

  const bottomBarItems = React.useMemo(() => {
    const preferredOrder: MenuId[] = [
      'dashboard',
      'journal',
      'schedule',
      'grades',
      'reports',
      'students',
      'teachers',
    ];
    const picked: typeof visibleNavItems = [];
    preferredOrder.forEach((id) => {
      if (picked.length >= 4) return;
      const found = visibleNavItems.find((item) => item.id === id);
      if (found) picked.push(found);
    });
    visibleNavItems.forEach((item) => {
      if (picked.length >= 4) return;
      if (!picked.some((p) => p.id === item.id)) picked.push(item);
    });
    return picked;
  }, [visibleNavItems]);

  const isDrawerMenuActive = !bottomBarItems.some((item) => item.id === activeMenu);

  const yearOptions = React.useMemo(() => {
    const set = new Set(settings.masterAcademicYears);
    if (session.academicYear) set.add(session.academicYear);
    (availableAcademicYears || []).forEach((yr) => {
      if (yr) set.add(yr);
    });
    return Array.from(set).filter(Boolean).sort();
  }, [settings.masterAcademicYears, session.academicYear, availableAcademicYears]);

  const scopedDb = useMemo(
    () => (db ? getPeriodScopedDatabase(db) : null),
    [db]
  );
  const roleScope = useMemo(
    () => (scopedDb ? resolveUserRoleScope(scopedDb) : null),
    [scopedDb]
  );

  useEffect(() => {
    const handleClickOutside = (e: MouseEvent) => {
      const target = e.target as Node;
      if (
        searchRef.current &&
        !searchRef.current.contains(target) &&
        (!mobileSearchRef.current || !mobileSearchRef.current.contains(target))
      ) {
        setSearchFocused(false);
      }
      if (notifRef.current && !notifRef.current.contains(target)) {
        setNotifOpen(false);
      }
      if (profileRef.current && !profileRef.current.contains(target)) {
        setProfileMenuOpen(false);
      }
    };
    document.addEventListener('mousedown', handleClickOutside);
    return () => document.removeEventListener('mousedown', handleClickOutside);
  }, []);

  const searchResults = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    if (!q) return [];
    const results: {
      id: string;
      title: string;
      subtitle: string;
      menu: MenuId;
      category: string;
    }[] = [];

    visibleNavItems.forEach((nav) => {
      if (
        nav.label.toLowerCase().includes(q) ||
        nav.shortLabel.toLowerCase().includes(q)
      ) {
        results.push({
          id: `nav-${nav.id}`,
          title: nav.label,
          subtitle: 'Menu Navigasi',
          menu: nav.id,
          category: 'Menu',
        });
      }
    });

    if (scopedDb && roleScope) {
      const canViewJournalItem = (j: { className: string; subject: string }) =>
        caps.isAdmin ||
        caps.isPrincipal ||
        (caps.isGuruMapel && roleScope.canWriteJournalFor(j.className, j.subject)) ||
        (caps.isWaliKelas && roleScope.homeroomClasses.includes(j.className)) ||
        (caps.isGuruBk && roleScope.counselingClasses.includes(j.className));

      scopedDb.journals.forEach((j) => {
        if (
          j.academicYear !== session.academicYear ||
          j.semester !== session.semester ||
          !canViewJournalItem(j)
        ) {
          return;
        }
        if (
          j.topic.toLowerCase().includes(q) ||
          j.subject.toLowerCase().includes(q) ||
          j.className.toLowerCase().includes(q)
        ) {
          results.push({
            id: `jrn-${j.id}`,
            title: `${j.subject} · ${j.className}`,
            subtitle: `${isPlannedJournal(j) ? '[Rencana] ' : ''}${j.topic} (${j.date})`,
            menu: 'journal',
            category: 'Jurnal',
          });
        }
      });

      scopedDb.schedules.forEach((s) => {
        if (
          s.academicYear !== session.academicYear ||
          s.semester !== session.semester ||
          !roleScope.isOwnSchedule(s)
        ) {
          return;
        }
        if (
          s.subject.toLowerCase().includes(q) ||
          s.className.toLowerCase().includes(q) ||
          s.teacherName.toLowerCase().includes(q)
        ) {
          results.push({
            id: `sch-${s.id}`,
            title: `${s.subject} · ${s.className}`,
            subtitle: `${s.day}, Jam ${s.jamKe} (${s.timeRange})`,
            menu: 'schedule',
            category: 'Jadwal',
          });
        }
      });

      if (caps.allowedMenus.includes('students')) {
        scopedDb.students.forEach((st) => {
          if (
            !caps.isAdmin &&
            !caps.isPrincipal &&
            !roleScope.canEditStudentRecord(st)
          ) {
            return;
          }
          if (
            st.name.toLowerCase().includes(q) ||
            st.className.toLowerCase().includes(q) ||
            st.nis.toLowerCase().includes(q)
          ) {
            results.push({
              id: `stu-${st.id}`,
              title: st.name,
              subtitle: `Kelas ${st.className} · NIS ${st.nis || '-'}`,
              menu: 'students',
              category: 'Siswa',
            });
          }
        });
      }

      if (caps.allowedMenus.includes('teachers')) {
        scopedDb.teachers.forEach((t) => {
          if (
            t.name.toLowerCase().includes(q) ||
            t.subject.toLowerCase().includes(q)
          ) {
            results.push({
              id: `tch-${t.id}`,
              title: t.name,
              subtitle: `${t.position} · ${t.subject}`,
              menu: 'teachers',
              category: 'Guru',
            });
          }
        });
      }
    }

    return results.slice(0, 8);
  }, [searchQuery, visibleNavItems, scopedDb, roleScope, session.academicYear, session.semester, caps]);

  const notifications = useMemo(() => {
    const list: {
      id: string;
      title: string;
      detail: string;
      menu: MenuId;
      tone: 'indigo' | 'amber' | 'rose';
    }[] = [];
    if (!scopedDb || !roleScope) return list;

    const todayIso = getTodayISO();
    const todayName = getIndonesianTodayName();
    const holidayStatus = isHolidayDate(
      scopedDb.academicEvents,
      todayIso,
      session.academicYear,
      session.semester,
      settings.effectiveDayMode || '5-hari'
    );

    holidayStatus.events.forEach((ev) => {
      const catMeta = ACADEMIC_EVENT_CATEGORY_META[ev.category];
      list.push({
        id: `cal-${ev.id}`,
        title: `${catMeta?.label || 'Agenda'}: ${ev.title}`,
        detail: ev.isHoliday
          ? 'Tanggal merah / libur sekolah — pengingat jurnal otomatis dijeda'
          : ev.description || 'Agenda Kalender Akademik hari ini',
        menu: caps.allowedMenus.includes('settings') ? 'settings' : 'dashboard',
        tone: ev.isHoliday ? 'rose' : 'amber',
      });
    });

    const todaySchedules = scopedDb.schedules.filter(
      (s) =>
        s.academicYear === session.academicYear &&
        s.semester === session.semester &&
        s.day === todayName &&
        (caps.isAdmin || caps.isPrincipal || roleScope.canWriteJournalFor(s.className, s.subject))
    );

    const todayScopedJournals = scopedDb.journals.filter((j) => {
      if (j.date !== todayIso) return false;
      if (caps.isAdmin || caps.isPrincipal) return true;
      if (caps.isGuruMapel) return roleScope.canWriteJournalFor(j.className, j.subject);
      if (caps.isWaliKelas) return roleScope.homeroomClasses.includes(j.className);
      if (caps.isGuruBk) return roleScope.counselingClasses.includes(j.className);
      return false;
    });
    const todayCompletedJournals = todayScopedJournals.filter((j) => !isPlannedJournal(j));
    const todayPlannedJournals = todayScopedJournals.filter((j) => isPlannedJournal(j));

    if (!holidayStatus.isHoliday) {
      todaySchedules.forEach((sch) => {
        const hasJournal = todayCompletedJournals.some(
          (j) =>
            j.className === sch.className &&
            j.subject.toLowerCase() === sch.subject.toLowerCase()
        );
        if (!hasJournal) {
          const hasPlanned = todayPlannedJournals.some(
            (j) =>
              j.className === sch.className &&
              j.subject.toLowerCase() === sch.subject.toLowerCase()
          );
          list.push({
            id: `pending-${sch.id}`,
            title: hasPlanned
              ? `Rencana jurnal perlu dicek: ${sch.subject} (${sch.className})`
              : `Jurnal belum diisi: ${sch.subject} (${sch.className})`,
            detail: `${sch.day}, Jam ${sch.jamKe} · ${sch.timeRange}`,
            menu: 'journal',
            tone: hasPlanned ? 'amber' : 'indigo',
          });
        }
      });
    }

    const alphaToday = todayCompletedJournals.reduce((sum, j) => {
      const aCount = Object.values(j.attendance || {}).filter((a) => a.status === 'A').length;
      return sum + aCount;
    }, 0);
    if (alphaToday > 0) {
      list.push({
        id: 'alpha-today',
        title: `${alphaToday} catatan Alpha hari ini`,
        detail: 'Periksa rincian presensi di menu Jurnal & Absensi',
        menu: 'journal',
        tone: 'rose',
      });
    }

    if (roleScope.emptyScopeNotice) {
      list.push({
        id: 'scope-notice',
        title: 'Informasi Penugasan Peran',
        detail: roleScope.emptyScopeNotice,
        menu: caps.allowedMenus.includes('teachers') ? 'teachers' : 'dashboard',
        tone: 'amber',
      });
    }

    return list.slice(0, 6);
  }, [scopedDb, roleScope, session.academicYear, session.semester, settings.effectiveDayMode, caps]);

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

  const isDark = theme.isDark;
  const displayName = session.userName || settings.teacherName || 'Pengguna';
  const initials = displayName
    .split(/\s+/)
    .filter(Boolean)
    .slice(0, 2)
    .map((p) => p[0]?.toUpperCase() || '')
    .join('') || 'PG';

  return (
    <div
      className={`min-h-screen flex print:block print:min-h-0 ${
        isDark
          ? 'bg-slate-950 theme-dark text-slate-100'
          : 'bg-gradient-to-br from-[#e7ecff] via-[#f4eef8] to-[#fdeee7] text-[#1f1c3b]'
      }`}
    >
      {/* Mobile backdrop */}
      {drawerOpen && (
        <div
          className="no-print fixed inset-0 z-40 bg-slate-950/50 backdrop-blur-xs lg:hidden"
          onClick={() => setDrawerOpen(false)}
          aria-hidden="true"
        />
      )}

      {/* Floating Left Sidebar (Desktop) & Slide-Drawer (Mobile/Tablet) */}
      <aside
        className={`no-print fixed inset-y-0 left-0 z-50 w-[84vw] max-w-[296px] lg:top-4 lg:bottom-4 lg:left-4 lg:w-[248px] lg:rounded-[28px] pt-safe pb-safe lg:pt-0 lg:pb-0 flex flex-col transition-transform duration-200 ease-out lg:translate-x-0 ${
          drawerOpen ? 'translate-x-0' : '-translate-x-full'
        } ${
          isDark
            ? `${theme.sidebarBg} border border-slate-800 text-slate-100`
            : 'bg-gradient-to-b from-[#fffaf8] via-[#fdf7fb] to-[#fbf6fd] border border-white/90 text-slate-800 shadow-[0_18px_45px_-18px_rgba(91,78,150,0.22)]'
        }`}
      >
        {/* Brand Header */}
        <div className="px-4 pt-4 lg:pt-5 pb-3 flex items-center justify-between shrink-0">
          <div className="flex items-center gap-2.5 min-w-0">
            {settings.identity?.sidebarLogo ? (
              <img
                src={settings.identity.sidebarLogo}
                alt="Logo Portal"
                referrerPolicy="no-referrer"
                className="w-10 h-10 rounded-2xl object-contain bg-white p-1 shadow-xs border border-white/80 shrink-0"
              />
            ) : (
              <div className="w-10 h-10 rounded-2xl bg-gradient-to-br from-[#ff8b8b] via-[#8b5cf6] to-[#38bdf8] flex items-center justify-center shadow-[0_6px_16px_rgba(124,93,250,0.28)] shrink-0">
                <BookOpenCheck className="w-5 h-5 text-white" />
              </div>
            )}
            <div className="min-w-0">
              <span
                className={`font-display block text-[15px] font-bold tracking-tight truncate ${
                  isDark ? 'text-white' : 'text-[#1e1b3a]'
                }`}
              >
                {settings.identity?.sidebarTitle || 'Portal E-Guru'}
              </span>
              <span
                className={`block text-[11px] truncate ${
                  isDark ? 'text-slate-400' : 'text-slate-500'
                }`}
              >
                {settings.identity?.sidebarSubtitle || settings.schoolName}
              </span>
            </div>
          </div>
          <button
            type="button"
            onClick={() => setDrawerOpen(false)}
            className={`lg:hidden min-w-[44px] min-h-[44px] -mr-2 flex items-center justify-center rounded-xl app-pressable ${
              isDark
                ? 'text-slate-400 hover:text-white hover:bg-white/10'
                : 'text-slate-500 hover:text-slate-900 hover:bg-slate-100'
            }`}
            aria-label="Tutup menu navigasi"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        {/* Mobile/Tablet Quick Period Switcher inside Drawer */}
        <div className="px-3 pb-2 md:hidden shrink-0">
          <div
            className={`rounded-2xl p-2.5 border space-y-2 ${
              isDark
                ? 'bg-slate-800/70 border-slate-700'
                : 'bg-white/90 border-indigo-100/90'
            }`}
          >
            <p className={`text-[11px] font-semibold px-1 ${isDark ? 'text-slate-400' : 'text-slate-500'}`}>
              Periode Akademik Aktif
            </p>
            <div className="grid grid-cols-2 gap-2">
              <select
                aria-label="Tahun Ajaran Aktif Mobile"
                value={session.academicYear}
                onChange={(e) => {
                  if (e.target.value === '__ADD_NEW_YEAR__') {
                    setDrawerOpen(false);
                    handleOpenNewYearModal();
                    return;
                  }
                  onChangePeriod(e.target.value, session.semester);
                }}
                className={`w-full rounded-xl px-2.5 py-2 text-xs font-semibold border focus:outline-none ${
                  isDark
                    ? 'bg-slate-900 border-slate-700 text-slate-100'
                    : 'bg-slate-50 border-slate-200 text-slate-800'
                }`}
              >
                {yearOptions.map((yr) => (
                  <option key={yr} value={yr}>
                    {yr}
                  </option>
                ))}
                {caps.canSwitchGlobalPeriod && (
                  <option value="__ADD_NEW_YEAR__">+ TA Baru...</option>
                )}
              </select>
              <select
                aria-label="Semester Aktif Mobile"
                value={session.semester}
                onChange={(e) =>
                  onChangePeriod(session.academicYear, e.target.value as SemesterType)
                }
                className={`w-full rounded-xl px-2.5 py-2 text-xs font-semibold border focus:outline-none ${
                  isDark
                    ? 'bg-slate-900 border-slate-700 text-slate-100'
                    : 'bg-slate-50 border-slate-200 text-slate-800'
                }`}
              >
                <option value="Ganjil">Ganjil</option>
                <option value="Genap">Genap</option>
              </select>
            </div>
          </div>
        </div>

        {/* Navigation Links */}
        <nav className="flex-1 px-3 py-2 space-y-1 overflow-y-auto table-scroll" aria-label="Navigasi utama">
          {visibleNavItems.map((item) => {
            const Icon = item.icon;
            const isActive = activeMenu === item.id;
            return (
              <button
                key={item.id}
                type="button"
                onClick={() => handleNavClick(item.id)}
                className={`app-pressable w-full flex items-center gap-3 px-3 min-h-[44px] lg:min-h-0 py-2.5 lg:py-2 rounded-2xl text-[13px] font-semibold transition-all whitespace-nowrap ${
                  isActive
                    ? isDark
                      ? theme.sidebarActiveBg
                      : 'bg-[#ede8ff] text-[#4c38e8] shadow-[inset_0_1px_0_rgba(255,255,255,0.8)]'
                    : isDark
                    ? 'text-slate-300 hover:text-white hover:bg-white/10'
                    : 'text-slate-600 hover:text-slate-900 hover:bg-white/80'
                }`}
              >
                <span
                  className={`w-7 h-7 rounded-xl flex items-center justify-center shrink-0 transition-transform ${
                    isActive
                      ? 'bg-[#7c5dfa] text-white shadow-xs'
                      : isDark
                      ? 'bg-slate-800 text-slate-300'
                      : `${item.iconTileClass} ${item.iconColorClass}`
                  }`}
                >
                  <Icon className="w-3.5 h-3.5" />
                </span>
                <span className="truncate">{item.shortLabel}</span>
              </button>
            );
          })}
        </nav>

        {/* Bottom Companion Artwork Card + Session Actions */}
        <div className="p-3 space-y-2.5 shrink-0">
          <div
            className={`rounded-[22px] p-3 text-center space-y-2.5 overflow-hidden ${
              isDark
                ? 'bg-slate-800/80 border border-slate-700'
                : 'bg-gradient-to-b from-[#fff1ec] to-[#fce7e4] border border-white/80 shadow-[0_10px_24px_-14px_rgba(244,114,182,0.3)]'
            }`}
          >
            <div className="relative mx-auto w-full h-24 rounded-2xl overflow-hidden bg-gradient-to-br from-[#ffd8cc] to-[#f8c6bc]">
              {!plantImgFailed ? (
                <img
                  src={SIDEBAR_PLANT_ASSET}
                  alt="Ilustrasi Ruang Belajar"
                  referrerPolicy="no-referrer"
                  onError={() => setPlantImgFailed(true)}
                  className="w-full h-full object-cover object-center"
                />
              ) : (
                <div className="w-full h-full flex items-center justify-center text-rose-500">
                  <Sparkles className="w-7 h-7" />
                </div>
              )}
            </div>
            <p
              className={`text-[11px] font-medium leading-snug px-1 ${
                isDark ? 'text-slate-300' : 'text-[#5b4752]'
              }`}
            >
              Kelola pembelajaran lebih tenang &amp; tertata.
            </p>
            {onOpenSelfProfile && !caps.isAdmin ? (
              <button
                type="button"
                onClick={() => {
                  onOpenSelfProfile();
                  setDrawerOpen(false);
                }}
                className="w-full py-2 px-3 rounded-full bg-gradient-to-r from-[#ff6a88] to-[#ff7d7a] hover:from-[#f95778] hover:to-[#ff6b68] text-white text-xs font-bold shadow-[0_6px_14px_rgba(255,106,136,0.32)] transition-all inline-flex items-center justify-center gap-1.5 whitespace-nowrap"
              >
                <UserCog className="w-3.5 h-3.5" />
                <span>Profil &amp; TTD Saya</span>
                <ArrowRight className="w-3.5 h-3.5" />
              </button>
            ) : caps.canSwitchGlobalPeriod && onOpenPeriodTransfer ? (
              <button
                type="button"
                onClick={() => {
                  onOpenPeriodTransfer();
                  setDrawerOpen(false);
                }}
                className="w-full py-2 px-3 rounded-full bg-gradient-to-r from-[#ff6a88] to-[#ff7d7a] hover:from-[#f95778] hover:to-[#ff6b68] text-white text-xs font-bold shadow-[0_6px_14px_rgba(255,106,136,0.32)] transition-all inline-flex items-center justify-center gap-1.5 whitespace-nowrap"
              >
                <span>Tarik Data Periode</span>
                <ArrowRight className="w-3.5 h-3.5" />
              </button>
            ) : (
              <button
                type="button"
                onClick={() => handleNavClick(caps.allowedMenus.includes('reports') ? 'reports' : 'dashboard')}
                className="w-full py-2 px-3 rounded-full bg-gradient-to-r from-[#ff6a88] to-[#ff7d7a] hover:from-[#f95778] hover:to-[#ff6b68] text-white text-xs font-bold shadow-[0_6px_14px_rgba(255,106,136,0.32)] transition-all inline-flex items-center justify-center gap-1.5 whitespace-nowrap"
              >
                <span>Cetak Laporan</span>
                <ArrowRight className="w-3.5 h-3.5" />
              </button>
            )}
          </div>

          <PWAInstallButton className="w-full justify-center rounded-2xl py-2" />

          <div className="flex items-center justify-between gap-2 px-1.5 pt-0.5">
            <div className="min-w-0">
              <p
                className={`text-xs font-bold truncate ${
                  isDark ? 'text-white' : 'text-slate-800'
                }`}
              >
                {displayName}
              </p>
              <p
                className={`text-[10px] truncate ${
                  isDark ? 'text-slate-400' : 'text-slate-500'
                }`}
              >
                {caps.role} · {caps.roleTitle}
              </p>
            </div>
              <button
                type="button"
                onClick={onLogout}
                title="Keluar Sesi"
                className={`app-pressable px-3 min-h-[44px] sm:min-h-0 py-2 sm:py-1.5 rounded-xl text-[11px] font-semibold inline-flex items-center gap-1 transition-colors whitespace-nowrap shrink-0 ${
                  isDark
                    ? 'bg-slate-800 text-slate-300 hover:bg-slate-700 hover:text-white'
                    : 'bg-slate-100 text-slate-600 hover:bg-rose-50 hover:text-rose-600'
                }`}
              >
                <LogOut className="w-3.5 h-3.5" />
                <span>Keluar</span>
              </button>
          </div>
        </div>
      </aside>

      {/* Main Content Shell */}
      <div className="flex-1 lg:pl-[264px] print:pl-0 print:block print:w-full flex flex-col min-w-0 lg:p-4">
        <div
          className={`flex-1 flex flex-col min-w-0 lg:rounded-[30px] overflow-x-clip print:rounded-none print:border-0 print:shadow-none ${
            isDark
              ? 'bg-slate-900/95 border border-slate-800'
              : 'bg-gradient-to-b from-[#fcfbff]/95 to-[#f9f6fc]/95 border border-white/95 shadow-[0_20px_55px_-22px_rgba(91,78,150,0.18)]'
          }`}
        >
          {/* Clean Top Bar */}
          <header
            className={`no-print sticky top-0 z-30 pt-safe backdrop-blur-md ${
              isDark
                ? 'bg-slate-900/92 border-b border-slate-800'
                : 'bg-[#fcfbff]/90 border-b border-indigo-100/60'
            }`}
          >
            <div className="h-14 sm:h-16 px-3 sm:px-6 lg:px-7 flex items-center justify-between gap-2 sm:gap-3">
              <div className="flex items-center gap-1.5 sm:gap-2.5 flex-1 min-w-0">
                <button
                  type="button"
                  onClick={() => setDrawerOpen(true)}
                  className={`lg:hidden min-w-[44px] min-h-[44px] -ml-1 flex items-center justify-center rounded-xl app-pressable shrink-0 ${
                    isDark
                      ? 'text-slate-300 hover:bg-slate-800'
                      : 'text-slate-600 hover:text-slate-900 hover:bg-white'
                  }`}
                  aria-label="Buka menu navigasi"
                >
                  <Menu className="w-5 h-5" />
                </button>

                {/* Mobile Compact Page Title + Period */}
                <div className="md:hidden min-w-0 flex-1">
                  <p className={`text-sm font-bold truncate leading-tight ${isDark ? 'text-white' : 'text-[#1e1b3a]'}`}>
                    {currentNav?.shortLabel || 'Portal E-Guru'}
                  </p>
                  <p className={`text-[10px] font-medium truncate leading-tight ${isDark ? 'text-slate-400' : 'text-slate-500'}`}>
                    TA {session.academicYear} · {session.semester}
                  </p>
                </div>

                {/* Tablet / Desktop Interactive Global Search */}
                <div ref={searchRef} className="hidden md:block relative flex-1 max-w-md">
                  <Search className="w-4 h-4 text-slate-400 absolute left-3.5 top-1/2 -translate-y-1/2 pointer-events-none" />
                  <input
                    type="text"
                    value={searchQuery}
                    onFocus={() => setSearchFocused(true)}
                    onChange={(e) => {
                      setSearchQuery(e.target.value);
                      setSearchFocused(true);
                    }}
                    placeholder={`Cari jurnal, jadwal, siswa, guru (${currentNav?.shortLabel || 'Portal'})...`}
                    aria-label="Cari di portal"
                    className={`w-full pl-10 pr-8 py-2 rounded-full text-xs sm:text-sm focus:outline-none transition-shadow ${
                      isDark
                        ? 'bg-slate-800 border border-slate-700 text-slate-100 placeholder:text-slate-400 focus:border-indigo-500'
                        : 'bg-white border border-indigo-100/90 text-slate-700 placeholder:text-slate-400 shadow-[0_4px_16px_rgba(91,78,150,0.06)] focus:border-[#7c5dfa]'
                    }`}
                  />
                  {searchQuery && (
                    <button
                      type="button"
                      onClick={() => setSearchQuery('')}
                      aria-label="Bersihkan pencarian"
                      className="absolute right-3 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-600"
                    >
                      <X className="w-3.5 h-3.5" />
                    </button>
                  )}

                  {searchFocused && searchQuery.trim().length > 0 && (
                    <div
                      className={`absolute left-0 right-0 mt-2 rounded-2xl border shadow-xl z-50 overflow-hidden ${
                        isDark
                          ? 'bg-slate-900 border-slate-700'
                          : 'bg-white border-indigo-100'
                      }`}
                    >
                      {searchResults.length === 0 ? (
                        <div className="px-4 py-3 text-xs text-slate-500">
                          Tidak ditemukan data yang cocok dengan &ldquo;{searchQuery}&rdquo;.
                        </div>
                      ) : (
                        <ul className="divide-y divide-slate-100 max-h-72 overflow-y-auto">
                          {searchResults.map((res) => (
                            <li key={res.id}>
                              <button
                                type="button"
                                onClick={() => {
                                  handleNavClick(res.menu);
                                  setSearchFocused(false);
                                  setSearchQuery('');
                                }}
                                className={`w-full px-4 py-2.5 text-left flex items-center justify-between gap-2 transition-colors ${
                                  isDark ? 'hover:bg-slate-800' : 'hover:bg-indigo-50/60'
                                }`}
                              >
                                <div className="min-w-0">
                                  <p
                                    className={`text-xs font-semibold truncate ${
                                      isDark ? 'text-white' : 'text-slate-900'
                                    }`}
                                  >
                                    {res.title}
                                  </p>
                                  <p className="text-[11px] text-slate-500 truncate">{res.subtitle}</p>
                                </div>
                                <span className="text-[10px] font-semibold text-indigo-600 shrink-0">
                                  {res.category}
                                </span>
                              </button>
                            </li>
                          ))}
                        </ul>
                      )}
                    </div>
                  )}
                </div>
              </div>

              {/* Right Controls: Mobile Search Toggle, Period Switcher (md+), Sync, Notification Bell, User Avatar */}
              <div className="flex items-center gap-1.5 sm:gap-2.5 shrink-0">
                <button
                  type="button"
                  onClick={() => setMobileSearchOpen((prev) => !prev)}
                  aria-label="Cari di portal"
                  className={`md:hidden w-11 h-11 rounded-full flex items-center justify-center transition-colors app-pressable ${
                    mobileSearchOpen
                      ? 'bg-indigo-600 text-white'
                      : isDark
                      ? 'bg-slate-800 border border-slate-700 text-slate-200'
                      : 'bg-white border border-indigo-100/90 text-slate-600 shadow-[0_4px_14px_rgba(91,78,150,0.06)]'
                  }`}
                >
                  {mobileSearchOpen ? <X className="w-4 h-4" /> : <Search className="w-4 h-4" />}
                </button>

                <div
                  className={`hidden md:flex items-center gap-1 sm:gap-1.5 rounded-full px-2.5 sm:px-3 py-1.5 text-xs ${
                    isDark
                      ? 'bg-slate-800 border border-slate-700 text-slate-200'
                      : 'bg-white border border-indigo-100/90 text-slate-700 shadow-[0_4px_14px_rgba(91,78,150,0.06)]'
                  }`}
                  title={
                    caps.canSwitchGlobalPeriod
                      ? 'Mengubah periode aktif sekolah secara global'
                      : 'Filter periode tampilan aktif untuk sesi Anda'
                  }
                >
                  <span className="text-[11px] font-semibold text-slate-400">TA</span>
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
                    className="compact-select bg-transparent text-xs font-semibold focus:outline-none cursor-pointer"
                  >
                    {yearOptions.map((yr) => (
                      <option key={yr} value={yr} className="text-slate-900">
                        {yr}
                      </option>
                    ))}
                    {caps.canSwitchGlobalPeriod && (
                      <option value="__ADD_NEW_YEAR__" className="text-indigo-700 font-semibold">
                        + Tahun Ajaran Baru...
                      </option>
                    )}
                  </select>
                  <span className="text-slate-300">·</span>
                  <select
                    aria-label="Semester Aktif"
                    value={session.semester}
                    onChange={(e) =>
                      onChangePeriod(session.academicYear, e.target.value as SemesterType)
                    }
                    className="compact-select bg-transparent text-xs font-semibold focus:outline-none cursor-pointer"
                  >
                    <option value="Ganjil" className="text-slate-900">
                      Ganjil
                    </option>
                    <option value="Genap" className="text-slate-900">
                      Genap
                    </option>
                  </select>
                </div>

                <PWAInstallButton compact className="hidden sm:inline-flex rounded-full min-h-[36px] h-9 px-3" />

                {onSyncNow && (
                  <button
                    type="button"
                    onClick={onSyncNow}
                    disabled={syncing}
                    title={
                      lastSyncedAt
                        ? `Sinkron Cloud Aktif (Draft & Deploy) — Klik untuk menyinkronkan (Terakhir: ${new Date(
                            lastSyncedAt
                          ).toLocaleTimeString('id-ID', {
                            hour: '2-digit',
                            minute: '2-digit',
                            second: '2-digit',
                          })})`
                        : 'Sinkron Cloud Aktif (Draft & Deploy) — Klik untuk menyinkronkan database & pengaturan'
                    }
                    aria-label={syncing ? 'Menyinkronkan Database...' : 'Sinkron Cloud Aktif'}
                    className={`app-pressable w-11 h-11 sm:w-auto sm:h-9 sm:px-3 rounded-full inline-flex items-center justify-center gap-1.5 text-xs font-semibold transition-all whitespace-nowrap shrink-0 cursor-pointer disabled:cursor-wait ${
                      syncing
                        ? isDark
                          ? 'bg-indigo-950/80 border border-indigo-600/80 text-indigo-200 shadow-[0_0_0_2px_rgba(99,102,241,0.2)]'
                          : 'bg-indigo-50 border border-indigo-300 text-[#4c38e8] shadow-[0_4px_16px_rgba(91,78,150,0.16)]'
                        : isDark
                        ? 'bg-slate-800 border border-slate-700 text-emerald-300 hover:bg-slate-700 hover:border-indigo-500/60'
                        : 'bg-white border border-emerald-200/90 text-slate-700 hover:bg-indigo-50 hover:border-indigo-200 hover:text-[#4c38e8] shadow-[0_4px_14px_rgba(91,78,150,0.08)]'
                    }`}
                  >
                    {syncing ? (
                      <>
                        <RefreshCw className="w-4 h-4 sm:w-3.5 sm:h-3.5 shrink-0 animate-spin text-indigo-600 dark:text-indigo-300" />
                        <span className="hidden sm:inline">Menyinkronkan Database...</span>
                      </>
                    ) : (
                      <>
                        <span className="hidden sm:inline-block w-2 h-2 rounded-full bg-emerald-500 shrink-0" />
                        <RefreshCw className="w-4 h-4 sm:w-3.5 sm:h-3.5 shrink-0 text-emerald-600 dark:text-emerald-400" />
                        <span className="hidden md:inline">Sinkron Cloud Aktif</span>
                        <span className="hidden sm:inline md:hidden">Sinkron</span>
                      </>
                    )}
                  </button>
                )}

                {/* Real Notification Bell */}
                <div ref={notifRef} className="relative">
                  <button
                    type="button"
                    onClick={() => setNotifOpen((prev) => !prev)}
                    aria-label="Notifikasi tugas dan kehadiran"
                    className={`app-pressable relative w-11 h-11 sm:w-9 sm:h-9 rounded-full flex items-center justify-center transition-colors ${
                      isDark
                        ? 'bg-slate-800 border border-slate-700 text-slate-200 hover:bg-slate-700'
                        : 'bg-white border border-indigo-100/90 text-[#6857e8] hover:bg-indigo-50 shadow-[0_4px_14px_rgba(91,78,150,0.08)]'
                    }`}
                  >
                    <Bell className="w-4 h-4" />
                    {notifications.length > 0 && (
                      <span className="absolute top-0.5 right-0.5 sm:-top-0.5 sm:-right-0.5 min-w-[17px] h-[17px] px-1 rounded-full bg-rose-500 text-white text-[10px] font-bold flex items-center justify-center tabular-nums">
                        {notifications.length}
                      </span>
                    )}
                  </button>

                  {notifOpen && (
                    <div
                      className={`absolute right-0 mt-2 w-80 max-w-[calc(100vw-1.5rem)] rounded-2xl border shadow-xl z-50 overflow-hidden ${
                        isDark
                          ? 'bg-slate-900 border-slate-700'
                          : 'bg-white border-indigo-100'
                      }`}
                    >
                      <div className="px-4 py-3 border-b border-slate-100 flex items-center justify-between">
                        <span className="text-xs font-bold">Ringkasan Aktivitas Hari Ini</span>
                        <span className="text-[11px] text-slate-400 tabular-nums">
                          {notifications.length} item
                        </span>
                      </div>
                      {notifications.length === 0 ? (
                        <div className="px-4 py-5 text-xs text-slate-500 text-center">
                          Semua jadwal dan jurnal hari ini sudah tercatat rapi.
                        </div>
                      ) : (
                        <ul className="divide-y divide-slate-100 max-h-72 overflow-y-auto">
                          {notifications.map((n) => (
                            <li key={n.id}>
                              <button
                                type="button"
                                onClick={() => {
                                  handleNavClick(n.menu);
                                  setNotifOpen(false);
                                }}
                                className={`w-full px-4 py-3 text-left transition-colors ${
                                  isDark ? 'hover:bg-slate-800' : 'hover:bg-indigo-50/50'
                                }`}
                              >
                                <p className="text-xs font-semibold">{n.title}</p>
                                <p className="text-[11px] text-slate-500 mt-0.5">{n.detail}</p>
                              </button>
                            </li>
                          ))}
                        </ul>
                      )}
                    </div>
                  )}
                </div>

                {/* User Profile Avatar */}
                <div ref={profileRef} className="relative">
                  <button
                    type="button"
                    onClick={() => setProfileMenuOpen((prev) => !prev)}
                    aria-label="Menu akun pengguna"
                    className="app-pressable w-11 h-11 sm:w-9 sm:h-9 rounded-full bg-gradient-to-br from-[#8b5cf6] to-[#6366f1] text-white text-xs font-bold flex items-center justify-center shadow-[0_6px_14px_rgba(99,102,241,0.3)] hover:brightness-105 transition-all"
                  >
                    {initials || <User className="w-4 h-4" />}
                  </button>

                  {profileMenuOpen && (
                    <div
                      className={`absolute right-0 mt-2 w-60 max-w-[calc(100vw-1.5rem)] rounded-2xl border shadow-xl z-50 overflow-hidden ${
                        isDark
                          ? 'bg-slate-900 border-slate-700'
                          : 'bg-white border-indigo-100'
                      }`}
                    >
                      <div className="px-4 py-3 border-b border-slate-100">
                        <p className="text-xs font-bold truncate">{displayName}</p>
                        <p className="text-[11px] text-slate-500 truncate">
                          {caps.role} · {session.email}
                        </p>
                      </div>
                      <div className="p-1.5 space-y-0.5">
                        {onOpenSelfProfile && !caps.isAdmin && (
                          <button
                            type="button"
                            onClick={() => {
                              onOpenSelfProfile();
                              setProfileMenuOpen(false);
                            }}
                            className={`w-full px-3 min-h-[44px] py-2 rounded-xl text-left text-xs font-semibold flex items-center gap-2 ${
                              isDark ? 'hover:bg-slate-800' : 'hover:bg-indigo-50 text-slate-700'
                            }`}
                          >
                            <UserCog className="w-3.5 h-3.5 text-indigo-600" />
                            Profil &amp; TTD Saya
                          </button>
                        )}
                        {caps.allowedMenus.includes('settings') && (
                          <button
                            type="button"
                            onClick={() => {
                              handleNavClick('settings');
                              setProfileMenuOpen(false);
                            }}
                            className={`w-full px-3 min-h-[44px] py-2 rounded-xl text-left text-xs font-semibold flex items-center gap-2 ${
                              isDark ? 'hover:bg-slate-800' : 'hover:bg-indigo-50 text-slate-700'
                            }`}
                          >
                            <Settings className="w-3.5 h-3.5 text-indigo-600" />
                            Pengaturan Sistem
                          </button>
                        )}
                        <button
                          type="button"
                          onClick={() => {
                            setProfileMenuOpen(false);
                            onLogout();
                          }}
                          className="w-full px-3 min-h-[44px] py-2 rounded-xl text-left text-xs font-semibold text-rose-600 hover:bg-rose-50 flex items-center gap-2"
                        >
                          <LogOut className="w-3.5 h-3.5" />
                          Keluar Sesi
                        </button>
                      </div>
                    </div>
                  )}
                </div>
              </div>
            </div>

            {/* Expandable Mobile Search Bar */}
            {mobileSearchOpen && (
              <div ref={mobileSearchRef} className="md:hidden px-3 pb-3 pt-1">
                <div className="relative">
                  <Search className="w-4 h-4 text-slate-400 absolute left-3.5 top-1/2 -translate-y-1/2 pointer-events-none" />
                  <input
                    type="text"
                    autoFocus
                    value={searchQuery}
                    onFocus={() => setSearchFocused(true)}
                    onChange={(e) => {
                      setSearchQuery(e.target.value);
                      setSearchFocused(true);
                    }}
                    placeholder="Cari jurnal, jadwal, siswa, guru..."
                    aria-label="Cari di portal"
                    className={`w-full pl-10 pr-10 py-2.5 rounded-2xl text-sm focus:outline-none ${
                      isDark
                        ? 'bg-slate-800 border border-slate-700 text-slate-100 placeholder:text-slate-400'
                        : 'bg-white border border-indigo-200 text-slate-800 placeholder:text-slate-400 shadow-sm'
                    }`}
                  />
                  {searchQuery && (
                    <button
                      type="button"
                      onClick={() => setSearchQuery('')}
                      aria-label="Bersihkan pencarian"
                      className="absolute right-1.5 top-1/2 -translate-y-1/2 w-9 h-9 flex items-center justify-center text-slate-400"
                    >
                      <X className="w-4 h-4" />
                    </button>
                  )}

                  {searchQuery.trim().length > 0 && (
                    <div
                      className={`mt-2 rounded-2xl border shadow-xl overflow-hidden ${
                        isDark ? 'bg-slate-900 border-slate-700' : 'bg-white border-indigo-100'
                      }`}
                    >
                      {searchResults.length === 0 ? (
                        <div className="px-4 py-3 text-xs text-slate-500">
                          Tidak ditemukan data untuk &ldquo;{searchQuery}&rdquo;.
                        </div>
                      ) : (
                        <ul className="divide-y divide-slate-100 max-h-64 overflow-y-auto">
                          {searchResults.map((res) => (
                            <li key={res.id}>
                              <button
                                type="button"
                                onClick={() => {
                                  handleNavClick(res.menu);
                                  setMobileSearchOpen(false);
                                  setSearchFocused(false);
                                  setSearchQuery('');
                                }}
                                className={`w-full px-4 py-3 text-left flex items-center justify-between gap-2 ${
                                  isDark ? 'hover:bg-slate-800' : 'hover:bg-indigo-50/60'
                                }`}
                              >
                                <div className="min-w-0">
                                  <p className={`text-xs font-semibold truncate ${isDark ? 'text-white' : 'text-slate-900'}`}>
                                    {res.title}
                                  </p>
                                  <p className="text-[11px] text-slate-500 truncate">{res.subtitle}</p>
                                </div>
                                <span className="text-[10px] font-semibold text-indigo-600 shrink-0">
                                  {res.category}
                                </span>
                              </button>
                            </li>
                          ))}
                        </ul>
                      )}
                    </div>
                  )}
                </div>
              </div>
            )}
          </header>

          <main className="flex-1 px-3 py-3.5 sm:p-6 lg:p-7 pb-[calc(5.25rem+env(safe-area-inset-bottom))] lg:pb-7 print:p-0 print:max-w-none max-w-[1440px] w-full mx-auto">
            {children}
          </main>
        </div>
      </div>

      {/* Native-like Fixed Bottom Tab Bar for Mobile & Tablet */}
      <nav
        aria-label="Navigasi bawah aplikasi"
        className={`no-print fixed bottom-0 inset-x-0 z-30 lg:hidden pb-safe border-t backdrop-blur-md ${
          isDark
            ? 'bg-slate-950/92 border-slate-800 text-slate-300'
            : 'bg-white/92 border-indigo-100/90 text-slate-600 shadow-[0_-8px_24px_-12px_rgba(91,78,150,0.2)]'
        }`}
      >
        <div
          className="grid items-center h-[54px] max-w-2xl mx-auto px-1"
          style={{
            gridTemplateColumns: `repeat(${bottomBarItems.length + 1}, minmax(0, 1fr))`,
          }}
        >
          {bottomBarItems.map((item) => {
            const Icon = item.icon;
            const isActive = activeMenu === item.id;
            return (
              <button
                key={item.id}
                type="button"
                onClick={() => handleNavClick(item.id)}
                className={`app-pressable relative flex flex-col items-center justify-center min-h-[48px] h-full px-1 transition-colors ${
                  isActive
                    ? isDark
                      ? 'text-indigo-400'
                      : 'text-[#5b44f2]'
                    : isDark
                    ? 'text-slate-400 hover:text-slate-200'
                    : 'text-slate-500 hover:text-slate-800'
                }`}
              >
                {isActive && (
                  <span
                    className="absolute top-0 w-7 h-0.5 rounded-full"
                    style={{ backgroundColor: theme.swatchPrimary }}
                  />
                )}
                <Icon className="w-5 h-5 shrink-0" />
                <span className="mt-0.5 text-[10px] font-semibold leading-tight truncate max-w-full">
                  {item.shortLabel === 'Jurnal & Absensi'
                    ? 'Jurnal'
                    : item.shortLabel === 'Jadwal Mengajar'
                    ? 'Jadwal'
                    : item.shortLabel === 'Nilai & Matriks'
                    ? 'Nilai'
                    : item.shortLabel === 'Cetak Laporan'
                    ? 'Laporan'
                    : item.shortLabel}
                </span>
              </button>
            );
          })}

          <button
            type="button"
            onClick={() => setDrawerOpen(true)}
            className={`app-pressable relative flex flex-col items-center justify-center min-h-[48px] h-full px-1 transition-colors ${
              isDrawerMenuActive || drawerOpen
                ? isDark
                  ? 'text-indigo-400'
                  : 'text-[#5b44f2]'
                : isDark
                ? 'text-slate-400 hover:text-slate-200'
                : 'text-slate-500 hover:text-slate-800'
            }`}
          >
            {isDrawerMenuActive && (
              <span
                className="absolute top-0 w-7 h-0.5 rounded-full"
                style={{ backgroundColor: theme.swatchPrimary }}
              />
            )}
            <Menu className="w-5 h-5 shrink-0" />
            <span className="mt-0.5 text-[10px] font-semibold leading-tight truncate max-w-full">
              Menu
            </span>
          </button>
        </div>
      </nav>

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
          <div className="flex flex-col-reverse sm:flex-row sm:flex-wrap justify-end gap-2 pt-2">
            <button
              type="button"
              onClick={() => setNewYearModalOpen(false)}
              className="app-pressable min-h-[44px] sm:min-h-0 px-3.5 py-2 rounded-lg border border-slate-200 text-xs font-semibold text-slate-700 hover:bg-slate-50"
            >
              Batal
            </button>
            <button
              type="submit"
              className="app-pressable min-h-[44px] sm:min-h-0 px-3.5 py-2 rounded-lg border border-indigo-200 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 text-xs font-semibold inline-flex items-center justify-center gap-1.5"
            >
              <Plus className="w-3.5 h-3.5" />
              Mulai Baru (Kosong)
            </button>
            {onCreateYearAndPull && (
              <button
                type="button"
                onClick={handleConfirmNewYearAndPull}
                disabled={!newYearInput.trim()}
                className="app-pressable min-h-[44px] sm:min-h-0 px-4 py-2 rounded-lg bg-indigo-600 hover:bg-indigo-700 disabled:bg-indigo-300 text-white text-xs font-semibold inline-flex items-center justify-center gap-1.5"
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
