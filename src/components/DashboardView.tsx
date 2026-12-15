import React, { useEffect, useMemo, useRef, useState } from 'react';
import Chart from 'chart.js/auto';
import {
  AlertCircle,
  Archive,
  ArrowRight,
  Award,
  BookOpen,
  CalendarCheck,
  CalendarDays,
  Check,
  CheckCircle2,
  ChevronDown,
  ChevronLeft,
  ChevronRight,
  ClipboardPlus,
  Clock,
  Copy,
  FileSpreadsheet,
  GraduationCap,
  Laptop,
  MoreHorizontal,
  Pencil,
  Plus,
  Printer,
  Sprout,
  Trash2,
  TrendingUp,
  Users,
} from 'lucide-react';
import {
  DayOfWeek,
  JournalEntry,
  MenuId,
  PortalDatabase,
  SemesterType,
  TeachingSchedule,
} from '../types';
import {
  exportDatasetToPdf,
  exportDatasetToWordDoc,
  exportRowsToXls,
  exportRowsToXlsx,
  printDatasetExact,
} from '../utils/exportHelpers';
import {
  ACADEMIC_EVENT_CATEGORY_META,
  areClassNamesEquivalent,
  calculateEffectiveSchoolDays,
  compareIsoDates,
  computeClassSummary,
  formatShortDateId,
  getEventsForDate,
  getPeriodScopedDatabase,
  getStudentsForClass,
  getTodayISO,
  isHolidayDate,
  isPlannedJournal,
  parseJamKeNumbers,
  summarizeAttendanceCounts,
  summarizeDataByPeriod,
  summarizeJournalRow,
} from '../utils/portalHelpers';
import { resolveUserRoleScope } from '../utils/rolePermissions';
import { PORTAL_THEMES } from '../utils/themeConfig';
import { ConfirmDialogState } from './FeedbackUI';
import { FormModal } from './FormModal';
import { TableExportToolbar } from './TableExportToolbar';

interface DashboardViewProps {
  db: PortalDatabase;
  onNavigate: (menu: MenuId) => void;
  onChangePeriod?: (academicYear: string, semester: SemesterType) => void;
  onStartJournalFromSchedule?: (schedule: TeachingSchedule) => void;
  onEditJournal: (journal: JournalEntry) => void;
  onDuplicateJournal: (journal: JournalEntry) => void;
  onDeleteJournals: (ids: string[]) => void;
  onToast: (type: 'success' | 'error' | 'info', message: string) => void;
  onConfirm: (cfg: Omit<ConfirmDialogState, 'open'>) => void;
}

const HERO_ILLUSTRATION = '/src/assets/images/hero_workspace_desk_1796173866847.jpg';
const CARD_IMG_JOURNAL = '/src/assets/images/card_journal_desk_1796173867759.jpg';
const CARD_IMG_GRADES = '/src/assets/images/card_books_stack_1796173867964.jpg';
const CARD_IMG_SCHEDULE = '/src/assets/images/card_horizon_hills_1796173868072.jpg';
const CARD_IMG_REPORTS = '/src/assets/images/card_daily_planner_1796173868883.jpg';

const INDONESIAN_MONTHS = [
  'Januari',
  'Februari',
  'Maret',
  'April',
  'Mei',
  'Juni',
  'Juli',
  'Agustus',
  'September',
  'Oktober',
  'November',
  'Desember',
];

const WEEKDAY_NAMES_FULL = ['Minggu', 'Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu'];
const DAY_ORDER: DayOfWeek[] = ['Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu'];

function getWeekdayNameFromIso(isoDate: string): string {
  const parsed = new Date(`${isoDate}T00:00:00`);
  if (Number.isNaN(parsed.getTime())) return 'Senin';
  return WEEKDAY_NAMES_FULL[parsed.getDay()] || 'Senin';
}

function buildSparklinePaths(values: number[]): { line: string; area: string } {
  const safe = values.length >= 2 ? values : [30, 48, 42, 68, 60, 86];
  const max = Math.max(...safe, 1);
  const min = Math.min(...safe, 0);
  const span = max - min || 1;
  const w = 160;
  const h = 44;
  const padY = 6;
  const points = safe.map((v, idx) => {
    const x = (idx / (safe.length - 1)) * w;
    const norm = (v - min) / span;
    const y = h - padY - norm * (h - padY * 2);
    return { x, y };
  });

  let line = `M ${points[0].x.toFixed(1)} ${points[0].y.toFixed(1)}`;
  for (let i = 0; i < points.length - 1; i++) {
    const p0 = points[i];
    const p1 = points[i + 1];
    const cx = ((p0.x + p1.x) / 2).toFixed(1);
    line += ` C ${cx} ${p0.y.toFixed(1)}, ${cx} ${p1.y.toFixed(1)}, ${p1.x.toFixed(1)} ${p1.y.toFixed(1)}`;
  }
  const area = `${line} L ${w} ${h} L 0 ${h} Z`;
  return { line, area };
}

function parseJamSortKey(jamKe: string): number {
  const m = String(jamKe || '').match(/\d+/);
  return m ? Number(m[0]) : 99;
}

export function DashboardView({
  db,
  onNavigate,
  onChangePeriod,
  onStartJournalFromSchedule,
  onEditJournal,
  onDuplicateJournal,
  onDeleteJournals,
  onToast,
  onConfirm,
}: DashboardViewProps) {
  const scopedDb = useMemo(() => getPeriodScopedDatabase(db), [db]);
  const { students, schedules, journals, grades, settings, session } = scopedDb;
  const theme = PORTAL_THEMES[settings.themeId] || PORTAL_THEMES['slate-indigo'];
  const isDark = theme.isDark;
  const roleScope = useMemo(() => resolveUserRoleScope(scopedDb), [scopedDb]);
  const { caps } = roleScope;

  const todayIso = useMemo(() => getTodayISO(), []);
  const [selectedDateIso, setSelectedDateIso] = useState<string>(todayIso);
  const [calendarMonth, setCalendarMonth] = useState<{ year: number; month: number }>(() => {
    const now = new Date();
    return { year: now.getFullYear(), month: now.getMonth() };
  });

  const [selectedLatestIds, setSelectedLatestIds] = useState<Set<string>>(new Set());
  const [goalsExpanded, setGoalsExpanded] = useState(false);
  const [classSummaryExpanded, setClassSummaryExpanded] = useState(false);
  const [latestJournalsExpanded, setLatestJournalsExpanded] = useState(false);
  const [todayReminderExpanded, setTodayReminderExpanded] = useState(false);
  const [archiveExpanded, setArchiveExpanded] = useState(false);
  const [heroImgFailed, setHeroImgFailed] = useState(false);
  const [failedShortcutIds, setFailedShortcutIds] = useState<Record<string, boolean>>({});
  const [selectedClassDetail, setSelectedClassDetail] = useState<string | null>(null);

  useEffect(() => {
    setSelectedLatestIds(new Set());
    setSelectedClassDetail(null);
  }, [session.academicYear, session.semester]);

  const scopedPeriodJournals = useMemo(
    () =>
      journals
        .filter((j) => {
          if (j.academicYear !== session.academicYear || j.semester !== session.semester) {
            return false;
          }
          if (caps.isAdmin || caps.isPrincipal) return true;
          if (caps.isGuruMapel) return roleScope.canWriteJournalFor(j.className, j.subject);
          if (caps.isWaliKelas) return roleScope.homeroomClasses.includes(j.className);
          if (caps.isGuruBk) return roleScope.counselingClasses.includes(j.className);
          return false;
        })
        .sort((a, b) => compareIsoDates(b.date, a.date)),
    [journals, session.academicYear, session.semester, caps, roleScope]
  );

  const activeJournals = useMemo(
    () => scopedPeriodJournals.filter((j) => !isPlannedJournal(j)),
    [scopedPeriodJournals]
  );

  const plannedPeriodJournals = useMemo(
    () => scopedPeriodJournals.filter((j) => isPlannedJournal(j)),
    [scopedPeriodJournals]
  );

  const activeGrades = useMemo(
    () =>
      grades.filter((g) => {
        if (
          g.academicYear !== session.academicYear ||
          g.semester !== session.semester ||
          g.score === null
        ) {
          return false;
        }
        if (caps.isAdmin || caps.isPrincipal) return true;
        if (caps.isGuruBk) return false;
        if (caps.isGuruMapel) return roleScope.canWriteGradeFor(g.className, g.subject);
        if (caps.isWaliKelas) return roleScope.homeroomClasses.includes(g.className);
        return false;
      }),
    [grades, session.academicYear, session.semester, caps, roleScope]
  );

  const activeSchedules = useMemo(
    () =>
      schedules.filter((s) => {
        if (s.academicYear !== session.academicYear || s.semester !== session.semester) {
          return false;
        }
        if (caps.isAdmin || caps.isPrincipal) return true;
        if (caps.isGuruMapel) return roleScope.canWriteJournalFor(s.className, s.subject);
        if (caps.isWaliKelas) return roleScope.homeroomClasses.includes(s.className);
        if (caps.isGuruBk) return roleScope.counselingClasses.includes(s.className);
        return false;
      }),
    [schedules, session.academicYear, session.semester, caps, roleScope]
  );

  const attendanceOverview = useMemo(
    () => summarizeAttendanceCounts(activeJournals),
    [activeJournals]
  );

  const averageScore = useMemo(() => {
    if (activeGrades.length === 0) return 0;
    const sum = activeGrades.reduce((acc, g) => acc + (g.score ?? 0), 0);
    return sum / activeGrades.length;
  }, [activeGrades]);

  const uniqueExamsCount = useMemo(() => {
    const keys = new Set(
      activeGrades.map((g) => `${g.className}__${g.subject}__${g.examType}`)
    );
    return keys.size;
  }, [activeGrades]);

  const classList = useMemo(() => {
    if (roleScope.allowedClasses !== null) {
      return roleScope.allowedClasses;
    }
    const set = new Set(settings.masterClasses);
    Object.keys(settings.specialClassMemberships || {}).forEach((cls) => {
      if (cls) set.add(cls);
    });
    students.forEach((s) => set.add(s.className));
    return Array.from(set);
  }, [roleScope.allowedClasses, settings.masterClasses, settings.specialClassMemberships, students]);

  const scopedStudentCount = useMemo(() => {
    if (caps.isAdmin || caps.isPrincipal) return students.length;
    if (caps.isGuruBk) return roleScope.counselingStudentIds.size;
    if (roleScope.allowedClasses !== null) {
      const allowedSet = new Set(roleScope.allowedClasses);
      return students.filter((s) => allowedSet.has(s.className)).length;
    }
    return students.length;
  }, [caps.isAdmin, caps.isPrincipal, caps.isGuruBk, roleScope, students]);

  const classSummaries = useMemo(
    () =>
      computeClassSummary(
        classList,
        students,
        activeJournals,
        activeGrades,
        settings.specialClassMemberships
      ),
    [classList, students, activeJournals, activeGrades, settings.specialClassMemberships]
  );

  const periodArchiveRows = useMemo(() => summarizeDataByPeriod(db), [db]);

  const selectedClassInfo = useMemo(() => {
    if (!selectedClassDetail) return null;
    const summary = classSummaries.find((c) => c.className === selectedClassDetail) || {
      className: selectedClassDetail,
      studentCount: 0,
      journalCount: 0,
      counts: { H: 0, S: 0, I: 0, A: 0, D: 0 },
      totalAttendance: 0,
      presentPercent: 100,
      avgScore: 0,
      gradedCount: 0,
    };

    const classStudents = getStudentsForClass(
      students,
      selectedClassDetail,
      settings.specialClassMemberships
    ).sort((a, b) => {
      const absA = Number.parseInt(a.absentNo || '', 10);
      const absB = Number.parseInt(b.absentNo || '', 10);
      const validA = Number.isFinite(absA) ? absA : 9999;
      const validB = Number.isFinite(absB) ? absB : 9999;
      if (validA !== validB) return validA - validB;
      return a.name.localeCompare(b.name, 'id');
    });

    const maleCount = classStudents.filter((s) => s.gender === 'L').length;
    const femaleCount = classStudents.filter((s) => s.gender === 'P').length;
    const homeroomNames = Array.from(
      new Set(classStudents.map((s) => (s.homeroomTeacher || '').trim()).filter(Boolean))
    );
    const counselorNames = Array.from(
      new Set(classStudents.map((s) => (s.counselorTeacher || '').trim()).filter(Boolean))
    );

    const classSchedules = activeSchedules
      .filter((s) => areClassNamesEquivalent(s.className, selectedClassDetail))
      .sort((a, b) => {
        const dayDiff = DAY_ORDER.indexOf(a.day) - DAY_ORDER.indexOf(b.day);
        if (dayDiff !== 0) return dayDiff;
        return a.jamKe.localeCompare(b.jamKe, 'id', { numeric: true });
      });

    const classJournals = activeJournals
      .filter((j) => areClassNamesEquivalent(j.className, selectedClassDetail))
      .slice(0, 6);

    const subjectSet = new Set<string>();
    classSchedules.forEach((s) => {
      if (s.subject) subjectSet.add(s.subject);
    });
    activeJournals
      .filter((j) => areClassNamesEquivalent(j.className, selectedClassDetail))
      .forEach((j) => {
        if (j.subject) subjectSet.add(j.subject);
      });
    activeGrades
      .filter((g) => areClassNamesEquivalent(g.className, selectedClassDetail))
      .forEach((g) => {
        if (g.subject) subjectSet.add(g.subject);
      });

    return {
      className: selectedClassDetail,
      summary,
      students: classStudents,
      maleCount,
      femaleCount,
      homeroomNames,
      counselorNames,
      schedules: classSchedules,
      journals: classJournals,
      subjects: Array.from(subjectSet).sort((a, b) => a.localeCompare(b, 'id')),
    };
  }, [
    selectedClassDetail,
    classSummaries,
    students,
    settings.specialClassMemberships,
    activeSchedules,
    activeJournals,
    activeGrades,
  ]);

  // Recent 7-day journal count & sparkline series derived from real records
  const thisWeekJournalCount = useMemo(() => {
    const cutoff = new Date();
    cutoff.setDate(cutoff.getDate() - 7);
    const cutoffIso = cutoff.toISOString().slice(0, 10);
    return activeJournals.filter((j) => j.date >= cutoffIso).length;
  }, [activeJournals]);

  const journalSpark = useMemo(() => {
    if (activeJournals.length === 0) return buildSparklinePaths([18, 32, 26, 44, 38, 56]);
    const countsByDate = new Map<string, number>();
    activeJournals
      .slice(0, 24)
      .reverse()
      .forEach((j) => {
        countsByDate.set(j.date, (countsByDate.get(j.date) || 0) + 1);
      });
    const series = Array.from(countsByDate.values()).slice(-7);
    return buildSparklinePaths(series.length >= 2 ? series : [1, (series[0] || 1) + 1, series[0] || 1, (series[0] || 1) + 2]);
  }, [activeJournals]);

  const attendanceSpark = useMemo(() => {
    const recent = activeJournals.slice(0, 7).reverse();
    if (recent.length < 2) {
      const base = attendanceOverview.presentPercent || 85;
      return buildSparklinePaths([base - 6, base - 2, base - 4, base + 1, base - 1, base]);
    }
    const series = recent.map((j) => {
      const s = summarizeJournalRow(j);
      return s.total > 0 ? (s.counts.H / s.total) * 100 : 100;
    });
    return buildSparklinePaths(series);
  }, [activeJournals, attendanceOverview.presentPercent]);

  const scoreSpark = useMemo(() => {
    const scores = classSummaries.map((c) => (c.gradedCount > 0 ? c.avgScore : 75)).slice(0, 7);
    if (scores.length < 2) {
      const avg = averageScore || 80;
      return buildSparklinePaths([avg - 5, avg - 1, avg - 3, avg + 2, avg, avg + 3]);
    }
    return buildSparklinePaths(scores);
  }, [classSummaries, averageScore]);

  const studentSpark = useMemo(() => {
    const counts = classSummaries.map((c) => c.studentCount).slice(0, 7);
    if (counts.length < 2) {
      return buildSparklinePaths([22, 28, 25, 34, 30, 36]);
    }
    return buildSparklinePaths(counts);
  }, [classSummaries]);

  // Selected calendar day schedules & logged journals
  const selectedWeekdayName = useMemo(
    () => getWeekdayNameFromIso(selectedDateIso),
    [selectedDateIso]
  );

  const journalDatesSet = useMemo(
    () => new Set(activeJournals.map((j) => j.date)),
    [activeJournals]
  );

  const selectedHolidayInfo = useMemo(
    () =>
      isHolidayDate(
        db.academicEvents,
        selectedDateIso,
        session.academicYear,
        session.semester,
        settings.effectiveDayMode || '5-hari'
      ),
    [
      db.academicEvents,
      selectedDateIso,
      session.academicYear,
      session.semester,
      settings.effectiveDayMode,
    ]
  );

  const monthEffectiveSummary = useMemo(() => {
    const { year, month } = calendarMonth;
    const daysInMonth = new Date(year, month + 1, 0).getDate();
    const startIso = `${year}-${String(month + 1).padStart(2, '0')}-01`;
    const endIso = `${year}-${String(month + 1).padStart(2, '0')}-${String(daysInMonth).padStart(2, '0')}`;
    return calculateEffectiveSchoolDays({
      startDate: startIso,
      endDate: endIso,
      events: db.academicEvents,
      academicYear: session.academicYear,
      semester: session.semester,
      effectiveDayMode: settings.effectiveDayMode || '5-hari',
    });
  }, [
    calendarMonth,
    db.academicEvents,
    session.academicYear,
    session.semester,
    settings.effectiveDayMode,
  ]);

  const dayScheduleItems = useMemo(() => {
    const matchingDay = activeSchedules
      .filter((s) => s.day === selectedWeekdayName)
      .sort((a, b) => parseJamSortKey(a.jamKe) - parseJamSortKey(b.jamKe));

    return matchingDay.map((sch) => {
      const matchedJournal = activeJournals.find(
        (j) =>
          j.date === selectedDateIso &&
          areClassNamesEquivalent(j.className, sch.className) &&
          j.subject.toLowerCase() === sch.subject.toLowerCase()
      );
      const matchedPlanned = matchedJournal
        ? null
        : plannedPeriodJournals.find(
            (j) =>
              j.date === selectedDateIso &&
              areClassNamesEquivalent(j.className, sch.className) &&
              j.subject.toLowerCase() === sch.subject.toLowerCase()
          );
      return {
        schedule: sch,
        loggedJournal: matchedJournal || null,
        plannedJournal: matchedPlanned || null,
      };
    });
  }, [activeSchedules, activeJournals, plannedPeriodJournals, selectedDateIso, selectedWeekdayName]);

  // Pengingat Jadwal Hari Ini yang Belum Diisi Jurnalnya (selalu mengacu pada hari ini)
  const todayReminder = useMemo(() => {
    const todayWeekdayName = getWeekdayNameFromIso(todayIso);
    const holidayInfo = isHolidayDate(
      db.academicEvents,
      todayIso,
      session.academicYear,
      session.semester,
      settings.effectiveDayMode || '5-hari'
    );
    const todaySchedules = activeSchedules
      .filter((s) => s.day === todayWeekdayName)
      .sort((a, b) => {
        const jamDiff = parseJamSortKey(a.jamKe) - parseJamSortKey(b.jamKe);
        if (jamDiff !== 0) return jamDiff;
        return a.className.localeCompare(b.className, 'id', { numeric: true });
      });

    const todayJournals = activeJournals.filter((j) => j.date === todayIso);
    const todayPlannedJournals = plannedPeriodJournals.filter((j) => j.date === todayIso);
    const pairCount = new Map<string, number>();
    todaySchedules.forEach((sch) => {
      const key = `${sch.className}__${sch.subject.toLowerCase()}`;
      pairCount.set(key, (pairCount.get(key) || 0) + 1);
    });

    const unloggedSchedules: {
      schedule: TeachingSchedule;
      plannedJournal: JournalEntry | null;
    }[] = [];
    let loggedCount = 0;

    todaySchedules.forEach((sch) => {
      const key = `${sch.className}__${sch.subject.toLowerCase()}`;
      const hasMultipleSamePair = (pairCount.get(key) || 0) > 1;
      const schPeriods = new Set(parseJamKeNumbers(sch.jamKe));

      const matchesSchedule = (j: JournalEntry) => {
        if (!areClassNamesEquivalent(j.className, sch.className)) return false;
        if (j.subject.toLowerCase() !== sch.subject.toLowerCase()) return false;
        if (!hasMultipleSamePair) return true;
        const jPeriods = parseJamKeNumbers(j.jamKe);
        if (jPeriods.length === 0 || schPeriods.size === 0) return true;
        return jPeriods.some((p) => schPeriods.has(p));
      };

      const matched = todayJournals.find(matchesSchedule);
      if (matched) {
        loggedCount += 1;
      } else {
        const plannedMatch = todayPlannedJournals.find(matchesSchedule) || null;
        unloggedSchedules.push({ schedule: sch, plannedJournal: plannedMatch });
      }
    });

    const plannedReadyCount = unloggedSchedules.filter((item) => Boolean(item.plannedJournal)).length;

    return {
      todayWeekdayName,
      holidayInfo,
      totalToday: todaySchedules.length,
      loggedCount,
      plannedReadyCount,
      unloggedSchedules,
    };
  }, [
    activeSchedules,
    activeJournals,
    plannedPeriodJournals,
    todayIso,
    db.academicEvents,
    session.academicYear,
    session.semester,
    settings.effectiveDayMode,
  ]);

  const fallbackDayJournals = useMemo(() => {
    const exactDate = activeJournals.filter((j) => j.date === selectedDateIso);
    return exactDate.length > 0 ? exactDate.slice(0, 5) : activeJournals.slice(0, 5);
  }, [activeJournals, selectedDateIso]);

  // Upcoming schedules rotated starting from today
  const upcomingSchedules = useMemo(() => {
    if (activeSchedules.length === 0) return [];
    const todayDayName = getWeekdayNameFromIso(todayIso);
    const todayIdx = DAY_ORDER.indexOf(todayDayName as DayOfWeek);
    const rotatedDays =
      todayIdx >= 0
        ? [...DAY_ORDER.slice(todayIdx), ...DAY_ORDER.slice(0, todayIdx)]
        : DAY_ORDER;

    return [...activeSchedules]
      .sort((a, b) => {
        const dDiff = rotatedDays.indexOf(a.day) - rotatedDays.indexOf(b.day);
        if (dDiff !== 0) return dDiff;
        return parseJamSortKey(a.jamKe) - parseJamSortKey(b.jamKe);
      })
      .slice(0, 4);
  }, [activeSchedules, todayIso]);

  // Mini calendar grid computation
  const calendarCells = useMemo(() => {
    const { year, month } = calendarMonth;
    const firstDayOfMonth = new Date(year, month, 1).getDay(); // 0 = Sun
    const daysInMonth = new Date(year, month + 1, 0).getDate();
    const prevMonthDays = new Date(year, month, 0).getDate();

    const cells: {
      iso: string;
      dayNumber: number;
      inCurrentMonth: boolean;
    }[] = [];

    for (let i = firstDayOfMonth - 1; i >= 0; i--) {
      const d = prevMonthDays - i;
      const prevDate = new Date(year, month - 1, d);
      const iso = `${prevDate.getFullYear()}-${String(prevDate.getMonth() + 1).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
      cells.push({ iso, dayNumber: d, inCurrentMonth: false });
    }

    for (let d = 1; d <= daysInMonth; d++) {
      const iso = `${year}-${String(month + 1).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
      cells.push({ iso, dayNumber: d, inCurrentMonth: true });
    }

    const remaining = (7 - (cells.length % 7)) % 7;
    for (let d = 1; d <= remaining; d++) {
      const nextDate = new Date(year, month + 1, d);
      const iso = `${nextDate.getFullYear()}-${String(nextDate.getMonth() + 1).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
      cells.push({ iso, dayNumber: d, inCurrentMonth: false });
    }

    return cells;
  }, [calendarMonth]);

  // Recommended quick workspace shortcuts matching reference 4-card strip
  const shortcutCards = useMemo(() => {
    const allCards: {
      id: string;
      menu: MenuId;
      title: string;
      desc: string;
      image: string;
      fallbackBg: string;
    }[] = [
      {
        id: 'journal',
        menu: 'journal',
        title: caps.isGuruBk ? 'Jurnal & Layanan BK' : 'Jurnal & Presensi',
        desc: 'Catat materi pertemuan & kehadiran siswa harian.',
        image: CARD_IMG_JOURNAL,
        fallbackBg: 'from-[#ede9fe] to-[#fde8f3]',
      },
      {
        id: 'grades',
        menu: 'grades',
        title: caps.isWaliKelas ? 'Leger & Matriks Nilai' : 'Input & Matriks Nilai',
        desc: 'Kelola nilai tugas, ulangan, dan rekap ketuntasan.',
        image: CARD_IMG_GRADES,
        fallbackBg: 'from-[#fce7f3] to-[#fef3c7]',
      },
      {
        id: 'schedule',
        menu: 'schedule',
        title: 'Jadwal Mengajar',
        desc: 'Pantau jam mengajar & buka form jurnal 1 klik.',
        image: CARD_IMG_SCHEDULE,
        fallbackBg: 'from-[#dcfce7] to-[#e0e7ff]',
      },
      {
        id: 'reports',
        menu: 'reports',
        title: 'Cetak Laporan Resmi',
        desc: 'Susun paket PDF/Word lengkap bertanda tangan digital.',
        image: CARD_IMG_REPORTS,
        fallbackBg: 'from-[#f3e8ff] to-[#ffedd5]',
      },
    ];

    const allowed = allCards.filter((c) => caps.allowedMenus.includes(c.menu));
    if (allowed.length < 4 && caps.allowedMenus.includes('students')) {
      allowed.push({
        id: 'students',
        menu: 'students',
        title: caps.isGuruBk ? 'Siswa Binaan' : 'Data Siswa',
        desc: 'Kelola profil peserta didik dan kelas perwalian.',
        image: CARD_IMG_GRADES,
        fallbackBg: 'from-[#d1fae5] to-[#e0f2fe]',
      });
    }
    if (allowed.length < 4 && caps.allowedMenus.includes('settings')) {
      allowed.push({
        id: 'settings',
        menu: 'settings',
        title: 'Pengaturan & Periode',
        desc: 'Atur tahun ajaran, master kelas, dan backup cloud.',
        image: CARD_IMG_SCHEDULE,
        fallbackBg: 'from-[#e0e7ff] to-[#fae8ff]',
      });
    }
    return allowed.slice(0, 4);
  }, [caps.allowedMenus, caps.isGuruBk, caps.isWaliKelas]);

  // Chart refs
  const doughnutRef = useRef<HTMLCanvasElement | null>(null);
  const attBarRef = useRef<HTMLCanvasElement | null>(null);
  const gradeBarRef = useRef<HTMLCanvasElement | null>(null);

  useEffect(() => {
    const canvas = doughnutRef.current;
    if (!canvas) return;

    const { counts } = attendanceOverview;
    const hasData = attendanceOverview.totalRecords > 0;

    const chart = new Chart(canvas, {
      type: 'doughnut',
      data: {
        labels: hasData
          ? ['Hadir (H)', 'Sakit (S)', 'Izin (I)', 'Alpha (A)', 'Dispensasi (D)']
          : ['Belum Ada Data'],
        datasets: [
          {
            data: hasData
              ? [counts.H, counts.S, counts.I, counts.A, counts.D]
              : [1],
            backgroundColor: hasData
              ? ['#34c77b', '#f5b638', '#38bdf8', '#f45c84', '#7c5dfa']
              : ['#e2e8f0'],
            borderWidth: 0,
            hoverOffset: 4,
          },
        ],
      },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        cutout: '66%',
        plugins: {
          legend: {
            position: 'bottom',
            labels: {
              boxWidth: 12,
              padding: 14,
              color: isDark ? '#cbd5e1' : '#475569',
              font: { family: 'Plus Jakarta Sans', size: 12 },
            },
          },
          tooltip: { enabled: hasData },
        },
      },
    });

    return () => chart.destroy();
  }, [attendanceOverview, isDark]);

  useEffect(() => {
    const canvas = attBarRef.current;
    if (!canvas) return;

    const chart = new Chart(canvas, {
      type: 'bar',
      data: {
        labels: classSummaries.map((c) => c.className),
        datasets: [
          {
            label: 'Kehadiran (%)',
            data: classSummaries.map((c) => Number(c.presentPercent.toFixed(1))),
            backgroundColor: '#7c5dfa',
            borderRadius: 8,
            maxBarThickness: 36,
          },
        ],
      },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        scales: {
          y: {
            beginAtZero: true,
            max: 100,
            ticks: { callback: (v) => `${v}%`, font: { size: 11 }, color: isDark ? '#94a3b8' : '#64748b' },
            grid: { color: isDark ? '#1e293b' : '#f1f5f9' },
          },
          x: {
            grid: { display: false },
            ticks: { font: { size: 11 }, color: isDark ? '#94a3b8' : '#64748b' },
          },
        },
        plugins: { legend: { display: false } },
      },
    });

    return () => chart.destroy();
  }, [classSummaries, isDark]);

  useEffect(() => {
    const canvas = gradeBarRef.current;
    if (!canvas) return;

    const chart = new Chart(canvas, {
      type: 'bar',
      data: {
        labels: classSummaries.map((c) => c.className),
        datasets: [
          {
            label: 'Rata-rata Nilai',
            data: classSummaries.map((c) => Number(c.avgScore.toFixed(1))),
            backgroundColor: '#f45c84',
            borderRadius: 8,
            maxBarThickness: 36,
          },
        ],
      },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        scales: {
          y: {
            beginAtZero: true,
            max: 100,
            ticks: { font: { size: 11 }, color: isDark ? '#94a3b8' : '#64748b' },
            grid: { color: isDark ? '#1e293b' : '#f1f5f9' },
          },
          x: {
            grid: { display: false },
            ticks: { font: { size: 11 }, color: isDark ? '#94a3b8' : '#64748b' },
          },
        },
        plugins: { legend: { display: false } },
      },
    });

    return () => chart.destroy();
  }, [classSummaries, isDark]);

  const latestJournals = activeJournals.slice(0, 8);

  const toggleSelectLatest = (id: string) => {
    setSelectedLatestIds((prev) => {
      const next = new Set(prev);
      if (next.has(id)) next.delete(id);
      else next.add(id);
      return next;
    });
  };

  const toggleSelectAllLatest = () => {
    if (
      latestJournals.length > 0 &&
      latestJournals.every((j) => selectedLatestIds.has(j.id))
    ) {
      setSelectedLatestIds(new Set());
    } else {
      setSelectedLatestIds(new Set(latestJournals.map((j) => j.id)));
    }
  };

  const deletableLatestIds = useMemo(
    () =>
      caps.canWriteJournals
        ? latestJournals
            .filter(
              (j) =>
                selectedLatestIds.has(j.id) &&
                roleScope.canWriteJournalFor(j.className, j.subject)
            )
            .map((j) => j.id)
        : [],
    [caps.canWriteJournals, latestJournals, selectedLatestIds, roleScope]
  );

  const handleBulkDeleteLatest = () => {
    if (deletableLatestIds.length === 0) {
      onToast('error', 'Tidak ada jurnal terpilih yang dapat Anda hapus sesuai lingkup peran.');
      return;
    }
    const count = deletableLatestIds.length;
    onConfirm({
      title: 'Hapus Jurnal Terpilih',
      description: `Hapus ${count} catatan jurnal terpilih beserta data presensinya?`,
      confirmLabel: `Hapus (${count})`,
      danger: true,
      onConfirm: () => {
        onDeleteJournals(deletableLatestIds);
        setSelectedLatestIds(new Set());
        onToast('success', `${count} jurnal berhasil dihapus.`);
      },
    });
  };

  const handleSingleDeleteLatest = (entry: JournalEntry) => {
    if (!caps.canWriteJournals || !roleScope.canWriteJournalFor(entry.className, entry.subject)) {
      onToast('error', 'Anda tidak memiliki izin menghapus jurnal ini.');
      return;
    }
    onConfirm({
      title: 'Hapus Jurnal Mengajar',
      description: `Hapus jurnal "${entry.topic}" kelas ${entry.className}?`,
      confirmLabel: 'Hapus Jurnal',
      danger: true,
      onConfirm: () => {
        onDeleteJournals([entry.id]);
        onToast('success', 'Jurnal berhasil dihapus.');
      },
    });
  };

  const buildClassSummaryDataset = () => ({
    headers: ['Kelas', 'Siswa', 'Jurnal', 'H', 'S', 'I', 'A', 'D', '% Hadir', 'Rata-rata Nilai'],
    rows: classSummaries.map((r) => [
      r.className,
      r.studentCount,
      r.journalCount,
      r.counts.H,
      r.counts.S,
      r.counts.I,
      r.counts.A,
      r.counts.D,
      `${r.presentPercent.toFixed(1)}%`,
      r.gradedCount > 0 ? Number(r.avgScore.toFixed(1)) : '-',
    ]),
  });

  const exportLatestSource =
    selectedLatestIds.size > 0
      ? latestJournals.filter((j) => selectedLatestIds.has(j.id))
      : latestJournals;

  const buildLatestDataset = () => ({
    headers: ['No', 'Tanggal', 'Jam', 'Kelas', 'Mata Pelajaran', 'Materi Pokok', 'H', 'S', 'I', 'A', 'D'],
    rows: exportLatestSource.map((j, idx) => {
      const s = summarizeJournalRow(j);
      return [
        idx + 1,
        formatShortDateId(j.date),
        j.jamKe,
        j.className,
        j.subject,
        j.topic,
        s.counts.H,
        s.counts.S,
        s.counts.I,
        s.counts.A,
        s.counts.D,
      ];
    }),
  });

  const cardSurface = isDark
    ? 'bg-slate-900 border border-slate-800'
    : 'bg-white/95 border border-white shadow-[0_12px_32px_-18px_rgba(91,78,150,0.16)]';

  const displayedGoals = goalsExpanded ? classSummaries : classSummaries.slice(0, 3);
  const fullName = session.userName || settings.teacherName || 'Bapak/Ibu Guru';

  const siaTotal =
    attendanceOverview.counts.S +
    attendanceOverview.counts.I +
    attendanceOverview.counts.A;

  return (
    <div className="space-y-5">
      {/* Row 1: Warm Pastel Hero Banner with Clay Workspace Illustration */}
      <section
        className={`relative rounded-[26px] overflow-hidden ${
          isDark
            ? `bg-gradient-to-r ${theme.bannerGradient} text-white border border-slate-800`
            : 'bg-gradient-to-r from-[#ffe6db] via-[#fff1ea] to-[#e6f0ff] border border-white/90 shadow-[0_14px_36px_-18px_rgba(124,93,250,0.22)]'
        }`}
      >
        <div className="grid grid-cols-1 lg:grid-cols-12 items-stretch">
          <div className="lg:col-span-7 p-4 sm:p-8 flex flex-col justify-center space-y-3 relative z-10">
            <div
              className={`flex flex-wrap items-center gap-x-2 gap-y-1 text-xs font-medium ${
                isDark ? 'text-indigo-100' : 'text-[#5b527a]'
              }`}
            >
              <span className="font-semibold text-[#6b4ce6] dark:text-indigo-200">
                {caps.role} · {caps.roleTitle}
              </span>
              <span aria-hidden="true">·</span>
              <span>{settings.schoolName}</span>
              <span aria-hidden="true">·</span>
              <span className="tabular-nums">
                TA {session.academicYear} ({session.semester})
              </span>
            </div>

            <h2
              className={`font-display text-2xl sm:text-[34px] font-extrabold tracking-tight leading-[1.15] ${
                isDark ? 'text-white' : 'text-[#1c163a]'
              }`}
            >
              <span className="block">Selamat datang,</span>
              <span className="block break-words">{fullName}</span>
            </h2>

            <p
              className={`text-sm leading-relaxed max-w-xl ${
                isDark ? 'text-indigo-100/90' : 'text-[#4c4569]'
              }`}
            >
              {caps.roleDescription} Lingkup aktif: {roleScope.scopeSummary}.
            </p>

            <div className="pt-1 flex flex-wrap items-center gap-2.5">
              {caps.canWriteJournals && (
                <button
                  type="button"
                  onClick={() => onNavigate('journal')}
                  className="app-pressable w-full sm:w-auto min-h-[44px] px-5 py-2.5 rounded-full bg-gradient-to-r from-[#7c5dfa] to-[#6845f4] hover:brightness-105 text-white text-xs sm:text-sm font-bold shadow-[0_8px_20px_rgba(124,93,250,0.36)] transition-all inline-flex items-center justify-center gap-2 whitespace-nowrap shrink-0"
                >
                  <Plus className="w-4 h-4" />
                  <span>{caps.isGuruBk ? 'Catat Layanan BK' : 'Catat Jurnal Baru'}</span>
                </button>
              )}
              {caps.canWriteGrades && caps.allowedMenus.includes('grades') && (
                <button
                  type="button"
                  onClick={() => onNavigate('grades')}
                  className={`app-pressable min-h-[44px] sm:min-h-0 flex-1 sm:flex-initial px-4 py-2.5 rounded-full text-xs sm:text-sm font-semibold transition-colors inline-flex items-center justify-center gap-2 whitespace-nowrap shrink-0 ${
                    isDark
                      ? 'bg-white/15 hover:bg-white/25 text-white'
                      : 'bg-white/85 hover:bg-white text-[#2a2252] border border-white shadow-xs'
                  }`}
                >
                  <FileSpreadsheet className="w-4 h-4 text-[#7c5dfa]" />
                  <span>{caps.isWaliKelas ? 'Leger & Nilai' : 'Input Nilai'}</span>
                </button>
              )}
              {caps.allowedMenus.includes('reports') && (
                <button
                  type="button"
                  onClick={() => onNavigate('reports')}
                  className={`app-pressable min-h-[44px] sm:min-h-0 flex-1 sm:flex-initial px-4 py-2.5 rounded-full text-xs sm:text-sm font-semibold transition-colors inline-flex items-center justify-center gap-2 whitespace-nowrap shrink-0 ${
                    isDark
                      ? 'bg-slate-900/40 hover:bg-slate-900/60 text-white'
                      : 'bg-white/85 hover:bg-white text-[#2a2252] border border-white shadow-xs'
                  }`}
                >
                  <Printer className="w-4 h-4 text-rose-500" />
                  <span>Cetak Laporan</span>
                </button>
              )}
            </div>
          </div>

          <div className="lg:col-span-5 relative min-h-[170px] sm:min-h-[200px] lg:min-h-[240px] overflow-hidden">
            {!heroImgFailed ? (
              <>
                <img
                  src={HERO_ILLUSTRATION}
                  alt="Ilustrasi meja kerja guru yang rapi dan cerah"
                  referrerPolicy="no-referrer"
                  onError={() => setHeroImgFailed(true)}
                  className="w-full h-full object-cover object-center"
                />
                {!isDark && (
                  <div
                    className="pointer-events-none hidden lg:block absolute inset-y-0 left-0 w-24 bg-gradient-to-r from-[#ffefe6] via-[#ffefe6]/70 to-transparent"
                    aria-hidden="true"
                  />
                )}
              </>
            ) : (
              <div className="w-full h-full bg-gradient-to-br from-[#ffd8c2] to-[#dcd6ff] flex items-center justify-center p-6">
                <BookOpen className="w-16 h-16 text-[#6845f4]/70" />
              </div>
            )}
          </div>
        </div>
      </section>

      {roleScope.emptyScopeNotice && (
        <div className="rounded-2xl border border-amber-200 bg-amber-50/90 px-4 py-3 text-xs sm:text-sm text-amber-900">
          <strong>Informasi Penugasan Peran ({caps.role}):</strong> {roleScope.emptyScopeNotice}
        </div>
      )}

      {/* Row 2: 4 Pastel KPI Sparkline Cards */}
      <section className="grid grid-cols-1 sm:grid-cols-2 xl:grid-cols-4 gap-4">
        {/* KPI 1: Lavender */}
        <div
          className={`rounded-[22px] p-4 sm:p-5 flex flex-col justify-between overflow-hidden ${
            isDark
              ? 'bg-slate-900 border border-slate-800'
              : 'bg-gradient-to-b from-[#edf2ff] to-[#f4f7ff] border border-white shadow-[0_10px_28px_-16px_rgba(99,102,241,0.22)]'
          }`}
        >
          <div>
            <div className="w-9 h-9 rounded-xl bg-[#7c5dfa] text-white flex items-center justify-center shadow-[0_6px_14px_rgba(124,93,250,0.3)]">
              <BookOpen className="w-4 h-4" />
            </div>
            <p className="mt-3 text-xs font-semibold text-slate-800 dark:text-slate-300">
              {caps.isGuruBk ? 'Layanan & Jurnal BK' : 'Total Jurnal'}
            </p>
            <p className="mt-0.5 font-display text-2xl sm:text-[28px] font-extrabold text-black dark:text-white tabular-nums">
              {activeJournals.length}
            </p>
            <p className="mt-1 text-[11px] font-medium text-emerald-700 dark:text-emerald-400 inline-flex items-center gap-1 tabular-nums">
              <TrendingUp className="w-3 h-3" />
              <span>
                +{thisWeekJournalCount} pertemuan 7 hari terakhir
                {plannedPeriodJournals.length > 0 ? ` · ${plannedPeriodJournals.length} rencana` : ''}
              </span>
            </p>
          </div>
          <svg viewBox="0 0 160 44" className="w-full h-11 mt-2 overflow-visible" aria-hidden="true">
            <defs>
              <linearGradient id="spark-purple" x1="0" y1="0" x2="0" y2="1">
                <stop offset="0%" stopColor="#7c5dfa" stopOpacity="0.28" />
                <stop offset="100%" stopColor="#7c5dfa" stopOpacity="0" />
              </linearGradient>
            </defs>
            <path d={journalSpark.area} fill="url(#spark-purple)" />
            <path d={journalSpark.line} fill="none" stroke="#7c5dfa" strokeWidth="2.2" strokeLinecap="round" />
          </svg>
        </div>

        {/* KPI 2: Rose Blush */}
        <div
          className={`rounded-[22px] p-4 sm:p-5 flex flex-col justify-between overflow-hidden ${
            isDark
              ? 'bg-slate-900 border border-slate-800'
              : 'bg-gradient-to-b from-[#fff0f4] to-[#fff6f8] border border-white shadow-[0_10px_28px_-16px_rgba(244,92,132,0.22)]'
          }`}
        >
          <div>
            <div className="w-9 h-9 rounded-xl bg-[#f45c84] text-white flex items-center justify-center shadow-[0_6px_14px_rgba(244,92,132,0.3)]">
              <CalendarCheck className="w-4 h-4" />
            </div>
            <p className="mt-3 text-xs font-semibold text-slate-800 dark:text-slate-300">
              Kehadiran (H)
            </p>
            <p className="mt-0.5 font-display text-2xl sm:text-[28px] font-extrabold text-black dark:text-white tabular-nums">
              {attendanceOverview.presentPercent.toFixed(1)}%
            </p>
            <p className="mt-1 text-[11px] font-medium text-emerald-700 dark:text-emerald-400 inline-flex items-center gap-1 tabular-nums">
              <TrendingUp className="w-3 h-3" />
              <span>
                {attendanceOverview.counts.H} dari {attendanceOverview.totalRecords} entri
              </span>
            </p>
          </div>
          <svg viewBox="0 0 160 44" className="w-full h-11 mt-2 overflow-visible" aria-hidden="true">
            <defs>
              <linearGradient id="spark-rose" x1="0" y1="0" x2="0" y2="1">
                <stop offset="0%" stopColor="#f45c84" stopOpacity="0.28" />
                <stop offset="100%" stopColor="#f45c84" stopOpacity="0" />
              </linearGradient>
            </defs>
            <path d={attendanceSpark.area} fill="url(#spark-rose)" />
            <path d={attendanceSpark.line} fill="none" stroke="#f45c84" strokeWidth="2.2" strokeLinecap="round" />
          </svg>
        </div>

        {/* KPI 3: Warm Cream Amber */}
        <div
          className={`rounded-[22px] p-4 sm:p-5 flex flex-col justify-between overflow-hidden ${
            isDark
              ? 'bg-slate-900 border border-slate-800'
              : 'bg-gradient-to-b from-[#fff7e5] to-[#fffaf0] border border-white shadow-[0_10px_28px_-16px_rgba(245,182,56,0.25)]'
          }`}
        >
          <div>
            <div className="w-9 h-9 rounded-xl bg-[#f5b638] text-white flex items-center justify-center shadow-[0_6px_14px_rgba(245,182,56,0.3)]">
              <Award className="w-4 h-4" />
            </div>
            <p className="mt-3 text-xs font-semibold text-slate-800 dark:text-slate-300">
              {caps.isGuruBk ? 'Kasus S / I / A' : 'Rata-rata Nilai'}
            </p>
            <p className="mt-0.5 font-display text-2xl sm:text-[28px] font-extrabold text-black dark:text-white tabular-nums">
              {caps.isGuruBk ? siaTotal : averageScore.toFixed(1)}
            </p>
            <p className="mt-1 text-[11px] font-medium text-emerald-700 dark:text-emerald-400 inline-flex items-center gap-1 tabular-nums">
              <TrendingUp className="w-3 h-3" />
              <span>
                {caps.isGuruBk
                  ? `S:${attendanceOverview.counts.S} · I:${attendanceOverview.counts.I} · A:${attendanceOverview.counts.A}`
                  : `${activeGrades.length} nilai · ${uniqueExamsCount} ujian`}
              </span>
            </p>
          </div>
          <svg viewBox="0 0 160 44" className="w-full h-11 mt-2 overflow-visible" aria-hidden="true">
            <defs>
              <linearGradient id="spark-amber" x1="0" y1="0" x2="0" y2="1">
                <stop offset="0%" stopColor="#f5b638" stopOpacity="0.3" />
                <stop offset="100%" stopColor="#f5b638" stopOpacity="0" />
              </linearGradient>
            </defs>
            <path d={scoreSpark.area} fill="url(#spark-amber)" />
            <path d={scoreSpark.line} fill="none" stroke="#f5b638" strokeWidth="2.2" strokeLinecap="round" />
          </svg>
        </div>

        {/* KPI 4: Soft Mint Emerald */}
        <div
          className={`rounded-[22px] p-4 sm:p-5 flex flex-col justify-between overflow-hidden ${
            isDark
              ? 'bg-slate-900 border border-slate-800'
              : 'bg-gradient-to-b from-[#eafbf2] to-[#f4fdf8] border border-white shadow-[0_10px_28px_-16px_rgba(52,199,123,0.24)]'
          }`}
        >
          <div>
            <div className="w-9 h-9 rounded-xl bg-[#34c77b] text-white flex items-center justify-center shadow-[0_6px_14px_rgba(52,199,123,0.3)]">
              <Sprout className="w-4 h-4" />
            </div>
            <p className="mt-3 text-xs font-semibold text-slate-800 dark:text-slate-300">
              {caps.isGuruBk
                ? 'Siswa Binaan'
                : caps.isWaliKelas
                ? 'Siswa Perwalian'
                : 'Siswa Lingkup'}
            </p>
            <p className="mt-0.5 font-display text-2xl sm:text-[28px] font-extrabold text-black dark:text-white tabular-nums">
              {scopedStudentCount}
            </p>
            <p className="mt-1 text-[11px] font-medium text-emerald-700 dark:text-emerald-400 inline-flex items-center gap-1 tabular-nums">
              <Users className="w-3 h-3" />
              <span>
                {classList.length} kelas aktif ·{' '}
                {caps.isGuruBk
                  ? `${attendanceOverview.counts.D} dispensasi`
                  : `${activeSchedules.length} jadwal`}
              </span>
            </p>
          </div>
          <svg viewBox="0 0 160 44" className="w-full h-11 mt-2 overflow-visible" aria-hidden="true">
            <defs>
              <linearGradient id="spark-mint" x1="0" y1="0" x2="0" y2="1">
                <stop offset="0%" stopColor="#34c77b" stopOpacity="0.28" />
                <stop offset="100%" stopColor="#34c77b" stopOpacity="0" />
              </linearGradient>
            </defs>
            <path d={studentSpark.area} fill="url(#spark-mint)" />
            <path d={studentSpark.line} fill="none" stroke="#34c77b" strokeWidth="2.2" strokeLinecap="round" />
          </svg>
        </div>
      </section>

      {/* Pengingat Jadwal Hari Ini yang Belum Diisi Jurnalnya */}
      {(todayReminder.totalToday > 0 || todayReminder.holidayInfo.isHoliday) && (
        <section className={`rounded-[24px] p-4 sm:p-5 ${cardSurface}`}>
          <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
            <div className="flex items-start gap-3 min-w-0">
              <div
                className={`w-10 h-10 rounded-xl flex items-center justify-center shrink-0 ${
                  todayReminder.holidayInfo.isHoliday
                    ? 'bg-rose-100 text-rose-600 dark:bg-rose-950/60 dark:text-rose-300'
                    : todayReminder.unloggedSchedules.length > 0
                    ? 'bg-amber-100 text-amber-700 dark:bg-amber-950/60 dark:text-amber-300'
                    : 'bg-emerald-100 text-emerald-700 dark:bg-emerald-950/60 dark:text-emerald-300'
                }`}
              >
                {todayReminder.holidayInfo.isHoliday ? (
                  <CalendarDays className="w-5 h-5" />
                ) : todayReminder.unloggedSchedules.length > 0 ? (
                  <AlertCircle className="w-5 h-5" />
                ) : (
                  <CheckCircle2 className="w-5 h-5" />
                )}
              </div>
              <div className="min-w-0">
                <h3 className="font-display text-base font-bold text-black dark:text-white">
                  Pengingat Jurnal Hari Ini — {todayReminder.todayWeekdayName},{' '}
                  {formatShortDateId(todayIso)}
                </h3>
                <p className="text-xs text-slate-600 dark:text-slate-300 mt-0.5 tabular-nums">
                  {todayReminder.holidayInfo.isHoliday
                    ? `Hari libur (${todayReminder.holidayInfo.reason}) · tidak ada kewajiban pengisian jurnal KBM`
                    : todayReminder.unloggedSchedules.length > 0
                    ? `${todayReminder.unloggedSchedules.length} dari ${todayReminder.totalToday} jadwal hari ini belum selesai dicatat${
                        todayReminder.plannedReadyCount > 0
                          ? ` (${todayReminder.plannedReadyCount} sudah ada rencana siap dicek)`
                          : ''
                      }${caps.isAdmin || caps.isPrincipal ? ' · pantauan sekolah' : ''}`
                    : `Semua ${todayReminder.totalToday} jadwal hari ini sudah terlaksana`}
                </p>
              </div>
            </div>

            {!todayReminder.holidayInfo.isHoliday && todayReminder.totalToday > 0 && (
              <div className="flex items-center gap-3 shrink-0 self-start sm:self-center">
                <div className="text-right tabular-nums">
                  <p className="text-sm font-extrabold font-mono-tabular text-slate-900 dark:text-white">
                    {todayReminder.loggedCount} / {todayReminder.totalToday}
                  </p>
                  <p className="text-[11px] text-slate-500">Jurnal Terlaksana</p>
                </div>
                {todayReminder.unloggedSchedules.length > 4 && (
                  <button
                    type="button"
                    onClick={() => setTodayReminderExpanded((prev) => !prev)}
                    className="app-pressable min-h-[38px] sm:min-h-0 px-3 py-1.5 rounded-lg border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 text-xs font-semibold text-slate-700 dark:text-slate-200 hover:bg-slate-50 whitespace-nowrap"
                  >
                    {todayReminderExpanded
                      ? 'Ringkas'
                      : `Lihat Semua (${todayReminder.unloggedSchedules.length})`}
                  </button>
                )}
              </div>
            )}
          </div>

          {!todayReminder.holidayInfo.isHoliday &&
            todayReminder.unloggedSchedules.length > 0 && (
              <div className="mt-4 grid grid-cols-1 md:grid-cols-2 gap-2.5">
                {(todayReminderExpanded
                  ? todayReminder.unloggedSchedules
                  : todayReminder.unloggedSchedules.slice(0, 4)
                ).map(({ schedule: sch, plannedJournal }) => {
                  const canWriteThis =
                    caps.canWriteJournals &&
                    roleScope.canWriteJournalFor(sch.className, sch.subject);
                  return (
                    <div
                      key={sch.id}
                      className={`rounded-xl border px-3.5 py-2.5 flex items-center justify-between gap-3 ${
                        isDark
                          ? 'border-slate-800 bg-slate-900/70'
                          : plannedJournal
                          ? 'border-indigo-200/90 bg-indigo-50/45'
                          : 'border-amber-200/80 bg-amber-50/40'
                      }`}
                    >
                      <div className="min-w-0">
                        <p className="text-xs sm:text-sm font-bold text-slate-900 dark:text-white truncate">
                          {sch.className} · {sch.subject}
                        </p>
                        <p className="text-[11px] text-slate-600 dark:text-slate-300 truncate tabular-nums mt-0.5">
                          {[
                            `Jam ${sch.jamKe}`,
                            sch.timeRange && sch.timeRange !== '-' ? sch.timeRange : '',
                            caps.isAdmin || caps.isPrincipal ? sch.teacherName : '',
                            sch.room ? `Ruang ${sch.room}` : '',
                            plannedJournal ? 'Rencana siap dicek' : '',
                          ]
                            .filter(Boolean)
                            .join(' · ')}
                        </p>
                      </div>

                      {canWriteThis ? (
                        plannedJournal ? (
                          <button
                            type="button"
                            onClick={() => onEditJournal(plannedJournal)}
                            className="app-pressable min-h-[40px] sm:min-h-0 px-3 py-1.5 rounded-lg bg-amber-600 hover:bg-amber-700 text-white text-xs font-semibold inline-flex items-center gap-1.5 whitespace-nowrap shrink-0"
                          >
                            <CheckCircle2 className="w-3.5 h-3.5" />
                            <span>Cek Rencana</span>
                          </button>
                        ) : (
                          <button
                            type="button"
                            onClick={() => {
                              if (onStartJournalFromSchedule) {
                                onStartJournalFromSchedule(sch);
                              } else {
                                onNavigate('journal');
                              }
                            }}
                            className="app-pressable min-h-[40px] sm:min-h-0 px-3 py-1.5 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white text-xs font-semibold inline-flex items-center gap-1.5 whitespace-nowrap shrink-0"
                          >
                            <ClipboardPlus className="w-3.5 h-3.5" />
                            <span>Isi Jurnal</span>
                          </button>
                        )
                      ) : (
                        <button
                          type="button"
                          onClick={() => onNavigate('schedule')}
                          className="app-pressable min-h-[40px] sm:min-h-0 px-3 py-1.5 rounded-lg border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 hover:bg-slate-50 text-slate-700 dark:text-slate-200 text-xs font-semibold whitespace-nowrap shrink-0"
                        >
                          Jadwal
                        </button>
                      )}
                    </div>
                  );
                })}
              </div>
            )}
        </section>
      )}

      {/* Row 3: Main Asymmetric 2-Column Workspace (Tasks/Goals left, Mini Calendar/Upcoming right) */}
      <section className="grid grid-cols-1 lg:grid-cols-12 gap-5 items-start">
        {/* Left Column */}
        <div className="lg:col-span-7 space-y-5">
          {/* Card A: Jadwal & Tugas Mengajar Hari Ini */}
          <div className={`rounded-[24px] p-4 sm:p-5 ${cardSurface}`}>
            <div className="flex items-center justify-between gap-3 mb-3">
              <div className="min-w-0">
                <h3 className="font-display text-base font-bold text-black dark:text-white truncate">
                  Agenda Mengajar — {selectedWeekdayName}
                </h3>
                <p className="text-xs text-slate-500 mt-0.5 tabular-nums">
                  {formatShortDateId(selectedDateIso)}
                  {selectedDateIso === todayIso ? ' · Hari Ini' : ''}
                </p>
              </div>
              <button
                type="button"
                onClick={() => onNavigate(dayScheduleItems.length > 0 ? 'schedule' : 'journal')}
                className="app-pressable min-h-[38px] sm:min-h-0 px-3 py-1.5 rounded-full text-xs font-semibold border border-indigo-100 dark:border-slate-700 bg-white dark:bg-slate-800 text-slate-700 dark:text-slate-200 hover:bg-indigo-50 transition-colors whitespace-nowrap shrink-0"
              >
                Lihat Semua
              </button>
            </div>

            {(selectedHolidayInfo.isHoliday || selectedHolidayInfo.events.length > 0) && (
              <div
                className={`mb-3 rounded-2xl px-3.5 py-2.5 border text-xs space-y-1.5 ${
                  selectedHolidayInfo.isHoliday
                    ? 'bg-rose-50/90 dark:bg-rose-950/40 border-rose-200 dark:border-rose-900/60 text-rose-900 dark:text-rose-200'
                    : 'bg-amber-50/85 dark:bg-amber-950/30 border-amber-200 dark:border-amber-900/60 text-amber-950 dark:text-amber-100'
                }`}
              >
                {selectedHolidayInfo.isHoliday && (
                  <div className="flex items-center justify-between gap-2 flex-wrap">
                    <span className="font-bold inline-flex items-center gap-1.5">
                      <CalendarDays className="w-3.5 h-3.5 shrink-0" />
                      <span>
                        {selectedHolidayInfo.isWeekend && !selectedHolidayInfo.events.some((e) => e.isHoliday)
                          ? 'Akhir Pekan · Sekolah Libur'
                          : `Hari Libur: ${selectedHolidayInfo.reason}`}
                      </span>
                    </span>
                    <span className="px-2 py-0.5 rounded-full text-[10px] font-bold bg-rose-100 dark:bg-rose-900/60 text-rose-700 dark:text-rose-200 whitespace-nowrap shrink-0">
                      KBM Diliburkan
                    </span>
                  </div>
                )}
                {selectedHolidayInfo.events.length > 0 && (
                  <div className="space-y-1">
                    {selectedHolidayInfo.events.map((ev) => {
                      const meta = ACADEMIC_EVENT_CATEGORY_META[ev.category];
                      return (
                        <div key={ev.id} className="flex flex-wrap items-center gap-1.5">
                          <span className={`px-1.5 py-0.5 rounded text-[10px] font-semibold border ${meta.badgeClass}`}>
                            {meta.label}
                          </span>
                          <span className="font-semibold">{ev.title}</span>
                          {ev.description && (
                            <span className="text-[11px] opacity-80">· {ev.description}</span>
                          )}
                        </div>
                      );
                    })}
                  </div>
                )}
              </div>
            )}

            {dayScheduleItems.length > 0 ? (
              <div className="divide-y divide-slate-100 dark:divide-slate-800">
                {dayScheduleItems.map(({ schedule, loggedJournal, plannedJournal }, idx) => {
                  const isDone = Boolean(loggedJournal);
                  const hasPlan = !isDone && Boolean(plannedJournal);
                  const tileStyles = [
                    'bg-indigo-100 text-indigo-600',
                    'bg-rose-100 text-rose-500',
                    'bg-sky-100 text-sky-600',
                    'bg-amber-100 text-amber-600',
                    'bg-emerald-100 text-emerald-600',
                  ];
                  const tileStyle = tileStyles[idx % tileStyles.length];
                  return (
                    <div
                      key={schedule.id}
                      className="py-3 first:pt-1 last:pb-1 flex items-center justify-between gap-3 group"
                    >
                      <div className="flex items-center gap-3 min-w-0">
                        <button
                          type="button"
                          onClick={() => {
                            if (loggedJournal) {
                              onEditJournal(loggedJournal);
                            } else if (plannedJournal) {
                              onEditJournal(plannedJournal);
                            } else if (onStartJournalFromSchedule) {
                              onStartJournalFromSchedule(schedule);
                            } else {
                              onNavigate('journal');
                            }
                          }}
                          title={
                            isDone
                              ? 'Sudah tercatat — klik untuk edit jurnal'
                              : hasPlan
                              ? 'Rencana jurnal tersedia — klik untuk cek & selesaikan'
                              : 'Belum diisi — klik untuk catat jurnal'
                          }
                          className={`w-6 h-6 rounded-full flex items-center justify-center shrink-0 transition-colors ${
                            isDone
                              ? 'bg-[#3b82f6] text-white shadow-xs'
                              : hasPlan
                              ? 'border-2 border-amber-500 text-amber-600 bg-amber-50 dark:bg-amber-950/50'
                              : 'border-2 border-slate-300 dark:border-slate-600 hover:border-[#7c5dfa]'
                          }`}
                        >
                          {isDone ? (
                            <Check className="w-3.5 h-3.5 stroke-[2.6]" />
                          ) : hasPlan ? (
                            <Clock className="w-3 h-3 stroke-[2.5]" />
                          ) : null}
                        </button>

                        <span className={`w-9 h-9 rounded-xl flex items-center justify-center shrink-0 ${tileStyle}`}>
                          {idx % 2 === 0 ? <Laptop className="w-4 h-4" /> : <BookOpen className="w-4 h-4" />}
                        </span>

                        <div className="min-w-0">
                          <div className="flex items-center gap-1.5 min-w-0 flex-wrap">
                            <p
                              className={`text-sm font-semibold truncate ${
                                isDone
                                  ? 'text-slate-700 dark:text-slate-300'
                                  : 'text-black dark:text-white'
                              }`}
                            >
                              {schedule.subject} · {schedule.className}
                            </p>
                            {selectedHolidayInfo.isHoliday && (
                              <span className="px-1.5 py-0.5 rounded text-[10px] font-semibold bg-rose-50 dark:bg-rose-950/60 border border-rose-200 dark:border-rose-800 text-rose-700 dark:text-rose-200 whitespace-nowrap shrink-0">
                                Hari Libur · KBM Diliburkan
                              </span>
                            )}
                          </div>
                          <p className="text-[11px] text-slate-500 truncate tabular-nums">
                            {schedule.timeRange || `Jam ke-${schedule.jamKe}`}
                            {schedule.room ? ` · Ruang ${schedule.room}` : ''}
                            {isDone
                              ? ' · Jurnal Terisi'
                              : hasPlan
                              ? ' · Rencana Siap Dicek'
                              : ' · Belum Diisi'}
                          </p>
                        </div>
                      </div>

                      <button
                        type="button"
                        onClick={() => {
                          if (loggedJournal) {
                            onEditJournal(loggedJournal);
                          } else if (plannedJournal) {
                            onEditJournal(plannedJournal);
                          } else if (onStartJournalFromSchedule) {
                            onStartJournalFromSchedule(schedule);
                          } else {
                            onNavigate('journal');
                          }
                        }}
                        className={`app-pressable min-h-[40px] sm:min-h-0 px-3 py-1.5 rounded-lg text-xs font-semibold inline-flex items-center gap-1 whitespace-nowrap shrink-0 ${
                          hasPlan
                            ? 'text-amber-700 dark:text-amber-300 bg-amber-50 hover:bg-amber-100 dark:bg-amber-950/50 dark:hover:bg-amber-900/60'
                            : 'text-[#6b4ce6] hover:bg-indigo-50 dark:hover:bg-slate-800'
                        }`}
                      >
                        {isDone ? (
                          <>
                            <Pencil className="w-3 h-3" />
                            <span>Edit</span>
                          </>
                        ) : hasPlan ? (
                          <>
                            <CheckCircle2 className="w-3.5 h-3.5" />
                            <span>Cek & Selesaikan</span>
                          </>
                        ) : (
                          <>
                            <MoreHorizontal className="w-4 h-4" />
                            <span>Catat</span>
                          </>
                        )}
                      </button>
                    </div>
                  );
                })}
              </div>
            ) : fallbackDayJournals.length > 0 ? (
              <div className="divide-y divide-slate-100 dark:divide-slate-800">
                {fallbackDayJournals.map((j, idx) => {
                  const sum = summarizeJournalRow(j);
                  const tileStyles = [
                    'bg-indigo-100 text-indigo-600',
                    'bg-rose-100 text-rose-500',
                    'bg-sky-100 text-sky-600',
                    'bg-amber-100 text-amber-600',
                    'bg-emerald-100 text-emerald-600',
                  ];
                  return (
                    <div
                      key={j.id}
                      className="py-3 first:pt-1 last:pb-1 flex items-center justify-between gap-3"
                    >
                      <div className="flex items-center gap-3 min-w-0">
                        <span className="w-6 h-6 rounded-full bg-[#3b82f6] text-white flex items-center justify-center shrink-0">
                          <Check className="w-3.5 h-3.5 stroke-[2.6]" />
                        </span>
                        <span className={`w-9 h-9 rounded-xl flex items-center justify-center shrink-0 ${tileStyles[idx % tileStyles.length]}`}>
                          <BookOpen className="w-4 h-4" />
                        </span>
                        <div className="min-w-0">
                          <p className="text-sm font-semibold text-black dark:text-white truncate">
                            {j.subject} · {j.className}
                          </p>
                          <p className="text-[11px] text-slate-500 truncate tabular-nums">
                            {formatShortDateId(j.date)} · Jam {j.jamKe} · H:{sum.counts.H}
                          </p>
                        </div>
                      </div>
                      {caps.canWriteJournals && roleScope.canWriteJournalFor(j.className, j.subject) && (
                        <button
                          type="button"
                          onClick={() => onEditJournal(j)}
                          className="px-2.5 py-1 rounded-lg text-xs font-semibold text-[#6b4ce6] hover:bg-indigo-50 dark:hover:bg-slate-800 whitespace-nowrap shrink-0"
                        >
                          Edit
                        </button>
                      )}
                    </div>
                  );
                })}
              </div>
            ) : (
              <div className="py-8 text-center space-y-2.5">
                <p className="text-xs sm:text-sm text-slate-500">
                  {selectedHolidayInfo.isHoliday
                    ? `Hari ${selectedWeekdayName} termasuk hari libur (${selectedHolidayInfo.reason || 'Akhir Pekan'}).`
                    : `Belum ada jadwal atau jurnal tercatat pada hari ${selectedWeekdayName}.`}
                </p>
                {caps.canWriteJournals && (
                  <button
                    type="button"
                    onClick={() => onNavigate('journal')}
                    className="px-4 py-2 rounded-full bg-[#ede8ff] text-[#4c38e8] text-xs font-bold hover:bg-[#e1d8ff] transition-colors inline-flex items-center gap-1.5"
                  >
                    <Plus className="w-3.5 h-3.5" />
                    <span>Catat Jurnal Pertama</span>
                  </button>
                )}
              </div>
            )}
          </div>

          {/* Card B: Progres Kehadiran & Nilai per Kelas */}
          <div className={`rounded-[24px] p-4 sm:p-5 ${cardSurface}`}>
            <div className="flex items-center justify-between gap-3 mb-3">
              <div className="min-w-0">
                <h3 className="font-display text-base font-bold text-black dark:text-white">
                  Progres Kehadiran per Kelas
                </h3>
                <p className="text-xs text-slate-500 mt-0.5 tabular-nums">
                  {classSummaries.length} kelas dalam periode aktif · Klik kelas untuk detail
                </p>
              </div>
              {classSummaries.length > 3 && (
                <button
                  type="button"
                  onClick={() => setGoalsExpanded((prev) => !prev)}
                  className="app-pressable min-h-[38px] sm:min-h-0 px-3 py-1.5 rounded-full text-xs font-semibold border border-indigo-100 dark:border-slate-700 bg-white dark:bg-slate-800 text-slate-700 dark:text-slate-200 hover:bg-indigo-50 transition-colors whitespace-nowrap shrink-0"
                >
                  {goalsExpanded ? 'Ringkas' : 'Lihat Semua'}
                </button>
              )}
            </div>

            {displayedGoals.length === 0 ? (
              <p className="py-6 text-center text-xs sm:text-sm text-slate-500">
                Belum ada data kelas pada periode ini.
              </p>
            ) : (
              <div className="space-y-1.5">
                {displayedGoals.map((cls, idx) => {
                  const pct = Math.min(100, Math.max(0, Math.round(cls.presentPercent)));
                  const barGradients = [
                    'from-[#6d5dfc] to-[#9fb5ff]',
                    'from-[#6366f1] to-[#c4b5fd]',
                    'from-[#34c77b] to-[#6ee7b7]',
                    'from-[#f45c84] to-[#fda4af]',
                  ];
                  const tileColors = [
                    'bg-rose-100 text-rose-500',
                    'bg-sky-100 text-sky-600',
                    'bg-emerald-100 text-emerald-600',
                    'bg-amber-100 text-amber-600',
                  ];
                  return (
                    <button
                      key={cls.className}
                      type="button"
                      onClick={() => setSelectedClassDetail(cls.className)}
                      className="app-pressable w-full flex items-center gap-3 p-2.5 sm:p-2 sm:-mx-2 rounded-2xl text-left hover:bg-indigo-50/70 dark:hover:bg-slate-800/70 transition-colors group"
                    >
                      <span
                        className={`w-9 h-9 rounded-xl flex items-center justify-center shrink-0 ${
                          tileColors[idx % tileColors.length]
                        }`}
                      >
                        <GraduationCap className="w-4 h-4" />
                      </span>
                      <div className="flex-1 min-w-0">
                        <div className="flex items-center justify-between gap-2 mb-1.5">
                          <span className="text-xs sm:text-sm font-semibold text-black dark:text-white group-hover:text-[#6b4ce6] truncate transition-colors">
                            {cls.className}
                            <span className="ml-1.5 text-[11px] font-normal text-slate-500 tabular-nums">
                              · {cls.studentCount} siswa · {cls.journalCount} jurnal
                              {cls.gradedCount > 0 ? ` · Rata-rata ${cls.avgScore.toFixed(1)}` : ''}
                            </span>
                          </span>
                          <span className="text-xs font-bold text-black dark:text-slate-200 tabular-nums shrink-0 inline-flex items-center gap-1">
                            <span>{pct}%</span>
                            <ChevronRight className="w-3.5 h-3.5 text-slate-400 group-hover:text-[#6b4ce6] group-hover:translate-x-0.5 transition-all" />
                          </span>
                        </div>
                        <div className="h-2.5 w-full rounded-full bg-slate-100 dark:bg-slate-800 overflow-hidden">
                          <div
                            className={`h-full rounded-full bg-gradient-to-r ${
                              barGradients[idx % barGradients.length]
                            } transition-all duration-300`}
                            style={{ width: `${pct}%` }}
                          />
                        </div>
                      </div>
                    </button>
                  );
                })}
              </div>
            )}
          </div>
        </div>

        {/* Right Column */}
        <div className="lg:col-span-5 space-y-5">
          {/* Card C: Interactive Mini Calendar */}
          <div className={`rounded-[24px] p-4 sm:p-5 ${cardSurface}`}>
            <div className="flex items-start justify-between gap-2 mb-3">
              <div>
                <h3 className="font-display text-base font-bold text-black dark:text-white">
                  {INDONESIAN_MONTHS[calendarMonth.month]} {calendarMonth.year}
                </h3>
                <p className="text-[11px] font-medium text-emerald-700 dark:text-emerald-300 mt-0.5 tabular-nums">
                  Hari Efektif: {monthEffectiveSummary.effectiveDays}/{monthEffectiveSummary.schoolWeekdays} hari ({monthEffectiveSummary.effectivePercent}%)
                  {monthEffectiveSummary.holidayWeekdayCount > 0
                    ? ` · ${monthEffectiveSummary.holidayWeekdayCount} libur`
                    : ''}
                </p>
              </div>
              <div className="flex items-center gap-1 shrink-0">
                <button
                  type="button"
                  onClick={() =>
                    setCalendarMonth((prev) =>
                      prev.month === 0
                        ? { year: prev.year - 1, month: 11 }
                        : { year: prev.year, month: prev.month - 1 }
                    )
                  }
                  aria-label="Bulan sebelumnya"
                  className="app-pressable w-10 h-10 sm:w-8 sm:h-8 rounded-full flex items-center justify-center text-slate-500 hover:bg-indigo-50 hover:text-indigo-700 transition-colors"
                >
                  <ChevronLeft className="w-4 h-4" />
                </button>
                <button
                  type="button"
                  onClick={() =>
                    setCalendarMonth((prev) =>
                      prev.month === 11
                        ? { year: prev.year + 1, month: 0 }
                        : { year: prev.year, month: prev.month + 1 }
                    )
                  }
                  aria-label="Bulan berikutnya"
                  className="app-pressable w-10 h-10 sm:w-8 sm:h-8 rounded-full flex items-center justify-center text-slate-500 hover:bg-indigo-50 hover:text-indigo-700 transition-colors"
                >
                  <ChevronRight className="w-4 h-4" />
                </button>
              </div>
            </div>

            <div className="grid grid-cols-7 gap-0.5 sm:gap-1 text-center text-[11px] font-semibold text-slate-400 mb-1.5">
              <span>Min</span>
              <span>Sen</span>
              <span>Sel</span>
              <span>Rab</span>
              <span>Kam</span>
              <span>Jum</span>
              <span>Sab</span>
            </div>

            <div className="grid grid-cols-7 gap-0.5 sm:gap-1 text-center text-xs tabular-nums">
              {calendarCells.map((cell) => {
                const isToday = cell.iso === todayIso;
                const isSelected = cell.iso === selectedDateIso;
                const hasJournal = journalDatesSet.has(cell.iso);
                const cellEvents = getEventsForDate(
                  db.academicEvents,
                  cell.iso,
                  session.academicYear,
                  session.semester
                );
                const hasHolidayEvent = cellEvents.some((ev) => ev.isHoliday);
                const hasNonHolidayEvent = cellEvents.some((ev) => !ev.isHoliday);
                const primaryEvent = cellEvents[0];
                const primaryMeta = primaryEvent
                  ? ACADEMIC_EVENT_CATEGORY_META[primaryEvent.category]
                  : null;
                const parts = cell.iso.split('-').map(Number);
                const dow =
                  parts.length === 3 && !parts.some(Number.isNaN)
                    ? new Date(parts[0], parts[1] - 1, parts[2]).getDay()
                    : 1;
                const isWeekendCell =
                  (settings.effectiveDayMode || '5-hari') === '6-hari'
                    ? dow === 0
                    : dow === 0 || dow === 6;

                const tooltipParts: string[] = [];
                if (cellEvents.length > 0) {
                  cellEvents.forEach((ev) => {
                    tooltipParts.push(
                      `${ACADEMIC_EVENT_CATEGORY_META[ev.category].label}: ${ev.title}`
                    );
                  });
                } else if (isWeekendCell) {
                  tooltipParts.push('Akhir pekan');
                }
                if (hasJournal) tooltipParts.push('Jurnal tercatat');

                return (
                  <button
                    key={cell.iso}
                    type="button"
                    title={tooltipParts.length > 0 ? tooltipParts.join(' · ') : formatShortDateId(cell.iso)}
                    onClick={() => setSelectedDateIso(cell.iso)}
                    className={`app-pressable relative h-9 w-full max-w-[38px] sm:h-8 sm:w-8 mx-auto rounded-full flex items-center justify-center transition-colors ${
                      isToday
                        ? 'bg-[#7c5dfa] text-white font-bold shadow-[0_4px_10px_rgba(124,93,250,0.35)]'
                        : isSelected
                        ? 'bg-[#fde68a] text-amber-950 font-bold'
                        : hasHolidayEvent
                        ? 'bg-rose-100 text-rose-700 dark:bg-rose-900/40 dark:text-rose-200 font-semibold hover:bg-rose-200'
                        : hasNonHolidayEvent
                        ? 'bg-amber-100/90 text-amber-900 dark:bg-amber-900/40 dark:text-amber-200 font-semibold hover:bg-amber-200'
                        : hasJournal
                        ? 'bg-sky-100 text-sky-800 dark:bg-sky-900/40 dark:text-sky-200 font-semibold hover:bg-sky-200'
                        : isWeekendCell && cell.inCurrentMonth
                        ? 'text-rose-400 dark:text-rose-400/80 hover:bg-rose-50 dark:hover:bg-slate-800'
                        : cell.inCurrentMonth
                        ? 'text-slate-700 dark:text-slate-300 hover:bg-indigo-50 dark:hover:bg-slate-800'
                        : 'text-slate-300 dark:text-slate-600'
                    }`}
                  >
                    <span>{cell.dayNumber}</span>
                    {primaryMeta && (
                      <span
                        className={`absolute bottom-0.5 left-1/2 -translate-x-1/2 w-1.5 h-1.5 rounded-full ${
                          isToday ? 'bg-white' : primaryMeta.dotClass
                        }`}
                      />
                    )}
                  </button>
                );
              })}
            </div>

            <div className="mt-3 pt-2.5 border-t border-slate-100 dark:border-slate-800 space-y-2 text-[11px] text-slate-500">
              <div className="flex flex-wrap items-center gap-x-3 gap-y-1">
                <span className="inline-flex items-center gap-1">
                  <span className="w-2 h-2 rounded-full bg-rose-500 inline-block" />
                  Libur
                </span>
                <span className="inline-flex items-center gap-1">
                  <span className="w-2 h-2 rounded-full bg-amber-500 inline-block" />
                  Ujian / Rapat
                </span>
                <span className="inline-flex items-center gap-1">
                  <span className="w-2 h-2 rounded-full bg-sky-500 inline-block" />
                  Jurnal Terisi
                </span>
                <span className="inline-flex items-center gap-1">
                  <span className="w-2 h-2 rounded-full bg-[#7c5dfa] inline-block" />
                  Hari Ini
                </span>
              </div>
              <div className="flex flex-wrap items-center justify-between gap-2">
                <span>Klik tanggal untuk lihat agenda hari tersebut</span>
                {selectedDateIso !== todayIso && (
                  <button
                    type="button"
                    onClick={() => {
                      const now = new Date();
                      setSelectedDateIso(todayIso);
                      setCalendarMonth({ year: now.getFullYear(), month: now.getMonth() });
                    }}
                    className="font-semibold text-[#6b4ce6] hover:underline whitespace-nowrap shrink-0"
                  >
                    Kembali ke Hari Ini
                  </button>
                )}
              </div>
            </div>
          </div>

          {/* Card D: Jadwal Terdekat (Upcoming) */}
          <div className={`rounded-[24px] p-4 sm:p-5 ${cardSurface}`}>
            <div className="flex items-center justify-between gap-3 mb-3">
              <h3 className="font-display text-base font-bold text-black dark:text-white">
                Jadwal Terdekat
              </h3>
              <button
                type="button"
                onClick={() => onNavigate('schedule')}
                className="app-pressable min-h-[38px] sm:min-h-0 px-3 py-1.5 rounded-full text-xs font-semibold border border-indigo-100 dark:border-slate-700 bg-white dark:bg-slate-800 text-slate-700 dark:text-slate-200 hover:bg-indigo-50 transition-colors whitespace-nowrap shrink-0"
              >
                Lihat Semua
              </button>
            </div>

            {upcomingSchedules.length === 0 ? (
              <div className="py-6 text-center space-y-2">
                <p className="text-xs text-slate-500">
                  Belum ada jadwal mengajar tersimpan di periode ini.
                </p>
                {caps.allowedMenus.includes('schedule') && (
                  <button
                    type="button"
                    onClick={() => onNavigate('schedule')}
                    className="px-3.5 py-1.5 rounded-full bg-indigo-50 text-[#6b4ce6] text-xs font-semibold hover:bg-indigo-100"
                  >
                    Kelola Jadwal
                  </button>
                )}
              </div>
            ) : (
              <div className="divide-y divide-slate-100 dark:divide-slate-800">
                {upcomingSchedules.map((sch, idx) => {
                  const badgeStyles = [
                    'bg-[#f3efff] text-[#6b4ce6]',
                    'bg-[#fff0eb] text-[#e15b47]',
                    'bg-[#e8f5ff] text-[#2b7de9]',
                    'bg-[#ecfdf5] text-[#159957]',
                  ];
                  return (
                    <button
                      key={sch.id}
                      type="button"
                      onClick={() => {
                        if (onStartJournalFromSchedule && caps.canWriteJournals) {
                          onStartJournalFromSchedule(sch);
                        } else {
                          onNavigate('schedule');
                        }
                      }}
                      className="w-full py-2.5 first:pt-1 last:pb-1 flex items-center justify-between gap-3 text-left hover:bg-indigo-50/40 dark:hover:bg-slate-800/50 rounded-xl px-1.5 -mx-1.5 transition-colors"
                    >
                      <div className="flex items-center gap-3 min-w-0">
                        <div
                          className={`w-11 h-11 rounded-xl flex flex-col items-center justify-center shrink-0 ${
                            badgeStyles[idx % badgeStyles.length]
                          }`}
                        >
                          <span className="text-[9px] font-bold uppercase tracking-wide leading-none">
                            {sch.day.slice(0, 3)}
                          </span>
                          <span className="text-sm font-extrabold tabular-nums leading-tight mt-0.5">
                            {sch.jamKe}
                          </span>
                        </div>
                        <div className="min-w-0">
                          <p className="text-sm font-semibold text-black dark:text-white truncate">
                            {sch.subject} · {sch.className}
                          </p>
                          <p className="text-[11px] text-slate-500 truncate inline-flex items-center gap-1 tabular-nums">
                            <Clock className="w-3 h-3 shrink-0" />
                            <span>
                              {sch.timeRange || `Jam ke-${sch.jamKe}`}
                              {sch.room ? ` · ${sch.room}` : ''}
                            </span>
                          </p>
                        </div>
                      </div>
                      <ArrowRight className="w-4 h-4 text-slate-400 shrink-0" />
                    </button>
                  );
                })}
              </div>
            )}
          </div>
        </div>
      </section>

      {/* Row 4: Recommended for You — 4 Illustrated Workspace Shortcuts */}
      {shortcutCards.length > 0 && (
        <section className={`rounded-[24px] p-4 sm:p-5 ${cardSurface}`}>
          <div className="flex items-center justify-between gap-3 mb-4">
            <div className="min-w-0">
              <h3 className="font-display text-base font-bold text-black dark:text-white">
                Pintasan Kerja Cepat
              </h3>
              <p className="text-xs text-slate-500 mt-0.5">
                Akses fitur utama sesuai peran {caps.role} dalam satu klik
              </p>
            </div>
            <button
              type="button"
              onClick={() => onNavigate(shortcutCards[0]?.menu || 'journal')}
              className="app-pressable min-h-[38px] sm:min-h-0 px-3 py-1.5 rounded-full text-xs font-semibold border border-indigo-100 dark:border-slate-700 bg-white dark:bg-slate-800 text-slate-700 dark:text-slate-200 hover:bg-indigo-50 transition-colors whitespace-nowrap shrink-0"
            >
              Lihat Semua
            </button>
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-2 xl:grid-cols-4 gap-4">
            {shortcutCards.map((card) => {
              const imgFailed = Boolean(failedShortcutIds[card.id]);
              return (
                <button
                  key={card.id}
                  type="button"
                  onClick={() => onNavigate(card.menu)}
                  className={`group text-left rounded-[20px] p-3 transition-all hover:-translate-y-0.5 ${
                    isDark
                      ? 'bg-slate-800/70 border border-slate-700 hover:border-indigo-500'
                      : 'bg-[#faf8fd] hover:bg-white border border-indigo-100/70 shadow-xs hover:shadow-[0_12px_26px_-14px_rgba(124,93,250,0.28)]'
                  }`}
                >
                  <div className="aspect-[4/3] w-full rounded-2xl overflow-hidden bg-slate-100 dark:bg-slate-800 mb-3">
                    {!imgFailed ? (
                      <img
                        src={card.image}
                        alt={card.title}
                        referrerPolicy="no-referrer"
                        onError={() =>
                          setFailedShortcutIds((prev) => ({ ...prev, [card.id]: true }))
                        }
                        className="w-full h-full object-cover group-hover:scale-[1.03] transition-transform duration-300"
                      />
                    ) : (
                      <div
                        className={`w-full h-full bg-gradient-to-br ${card.fallbackBg} flex items-center justify-center`}
                      >
                        <CalendarDays className="w-8 h-8 text-indigo-600" />
                      </div>
                    )}
                  </div>
                  <div className="flex items-end justify-between gap-2 px-0.5">
                    <div className="min-w-0">
                      <h4 className="text-sm font-bold text-black dark:text-white truncate">
                        {card.title}
                      </h4>
                      <p className="text-[11px] text-slate-500 mt-0.5 line-clamp-2 leading-relaxed">
                        {card.desc}
                      </p>
                    </div>
                    <span className="w-8 h-8 rounded-full bg-white dark:bg-slate-700 border border-indigo-100 dark:border-slate-600 text-[#6b4ce6] dark:text-indigo-300 flex items-center justify-center shrink-0 group-hover:bg-[#7c5dfa] group-hover:text-white transition-colors">
                      <ArrowRight className="w-3.5 h-3.5" />
                    </span>
                  </div>
                </button>
              );
            })}
          </div>
        </section>
      )}

      {/* Row 5: 3 Grafik Interaktif (Chart.js) */}
      <section className="grid grid-cols-1 lg:grid-cols-3 gap-5">
        <div className={`rounded-[24px] p-5 flex flex-col ${cardSurface}`}>
          <h3 className="font-display text-sm font-bold text-black dark:text-white">
            Komposisi Kehadiran
          </h3>
          <p className="text-xs text-slate-500 mt-0.5">
            Distribusi status H, S, I, A, dan D pada periode aktif
          </p>
          <div className="mt-4 h-60 relative">
            <canvas ref={doughnutRef} />
          </div>
        </div>

        <div className={`rounded-[24px] p-5 flex flex-col ${cardSurface}`}>
          <h3 className="font-display text-sm font-bold text-black dark:text-white">
            Persentase Kehadiran per Kelas
          </h3>
          <p className="text-xs text-slate-500 mt-0.5">
            Rasio kehadiran (H) dibandingkan total presensi per kelas
          </p>
          <div className="mt-4 h-60 relative">
            <canvas ref={attBarRef} />
          </div>
        </div>

        <div className={`rounded-[24px] p-5 flex flex-col ${cardSurface}`}>
          <h3 className="font-display text-sm font-bold text-black dark:text-white">
            Rata-rata Nilai per Kelas
          </h3>
          <p className="text-xs text-slate-500 mt-0.5">
            Capaian rerata skor seluruh jenis ujian per kelas
          </p>
          <div className="mt-4 h-60 relative">
            <canvas ref={gradeBarRef} />
          </div>
        </div>
      </section>

      {/* Row 6: Expandable Rekap Kehadiran & Nilai per Kelas */}
      <section className={`rounded-[24px] overflow-hidden ${cardSurface}`}>
        <div
          className={`px-5 py-4 flex flex-col lg:flex-row lg:items-center lg:justify-between gap-3 ${
            classSummaryExpanded ? 'border-b border-slate-200 dark:border-slate-800' : ''
          }`}
        >
          <button
            type="button"
            onClick={() => setClassSummaryExpanded((prev) => !prev)}
            aria-expanded={classSummaryExpanded}
            className="flex items-center justify-between gap-3 text-left flex-1 min-w-0 group"
          >
            <div className="min-w-0">
              <div className="flex flex-wrap items-center gap-2">
                <h3 className="font-display text-sm font-bold text-black dark:text-white group-hover:text-[#6b4ce6] transition-colors">
                  Rekap Kehadiran &amp; Nilai per Kelas
                </h3>
                <span className="text-xs text-slate-500 tabular-nums">
                  · {classSummaries.length} kelas
                </span>
              </div>
              <p className="text-xs text-slate-500 mt-0.5">
                Ringkasan siswa, pertemuan KBM, presensi, dan nilai rata-rata
              </p>
            </div>
            <span className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-full border border-indigo-100 dark:border-slate-700 bg-[#faf8fd] dark:bg-slate-800 group-hover:bg-indigo-50 text-xs font-semibold text-slate-700 dark:text-slate-200 whitespace-nowrap shrink-0 transition-colors">
              <span>{classSummaryExpanded ? 'Ciutkan' : 'Tampilkan'}</span>
              <ChevronDown
                className={`w-4 h-4 text-slate-500 transition-transform duration-150 ${
                  classSummaryExpanded ? 'rotate-180' : ''
                }`}
              />
            </span>
          </button>
          {classSummaryExpanded && (
            <TableExportToolbar
              onExportXlsx={() => {
                const { headers, rows } = buildClassSummaryDataset();
                exportRowsToXlsx('Rekap Kelas', headers, rows, `Rekap_Kelas_${getTodayISO()}.xlsx`);
                onToast('success', 'Rekap kelas diekspor ke XLSX.');
              }}
              onExportXls={() => {
                const { headers, rows } = buildClassSummaryDataset();
                exportRowsToXls('Rekap Kelas', headers, rows, `Rekap_Kelas_${getTodayISO()}.xls`);
                onToast('success', 'Rekap kelas diekspor ke XLS.');
              }}
              onExportWord={(cfg) => {
                const { headers, rows } = buildClassSummaryDataset();
                exportDatasetToWordDoc({
                  db: scopedDb,
                  title: 'REKAP KEHADIRAN & NILAI PER KELAS',
                  subtitle: `TA ${session.academicYear} · Semester ${session.semester}`,
                  headers,
                  rows,
                  filename: `Rekap_Kelas_${getTodayISO()}.doc`,
                  orientation: cfg.orientation,
                  paperSize: cfg.paperSize,
                });
                onToast('success', 'Dokumen Word (.doc) Rekap Kelas diunduh.');
              }}
              onExportPdf={(cfg) => {
                const { headers, rows } = buildClassSummaryDataset();
                exportDatasetToPdf({
                  db: scopedDb,
                  title: 'REKAP KEHADIRAN & NILAI PER KELAS',
                  subtitle: `TA ${session.academicYear} · Semester ${session.semester}`,
                  headers,
                  rows,
                  filename: `Rekap_Kelas_${getTodayISO()}.pdf`,
                  orientation: cfg.orientation,
                  paperSize: cfg.paperSize,
                });
                onToast('success', 'Dokumen PDF Rekap Kelas diunduh.');
              }}
              onPrint={(cfg) => {
                const { headers, rows } = buildClassSummaryDataset();
                printDatasetExact({
                  db: scopedDb,
                  title: 'REKAP KEHADIRAN & NILAI PER KELAS',
                  subtitle: `TA ${session.academicYear} · Semester ${session.semester}`,
                  headers,
                  rows,
                  orientation: cfg.orientation,
                  paperSize: cfg.paperSize,
                });
                onToast('info', 'Menyiapkan tampilan cetak rekap kelas...');
              }}
            />
          )}
        </div>
        {classSummaryExpanded && (
          <>
            {/* Mobile Cards Rekap Kelas (< 768px) */}
            <div className="md:hidden divide-y divide-slate-100 dark:divide-slate-800">
              {classSummaries.length === 0 ? (
                <p className="px-4 py-8 text-center text-sm text-slate-500">
                  Belum ada kelas terdaftar. Tambahkan kelas di Pengaturan atau impor data siswa.
                </p>
              ) : (
                classSummaries.map((row) => (
                  <button
                    key={row.className}
                    type="button"
                    onClick={() => setSelectedClassDetail(row.className)}
                    className="app-pressable w-full p-4 text-left hover:bg-indigo-50/40 dark:hover:bg-slate-800/40 transition-colors space-y-2"
                  >
                    <div className="flex items-center justify-between gap-2">
                      <span className="text-sm font-bold text-slate-900 dark:text-white inline-flex items-center gap-1.5">
                        <span>{row.className}</span>
                        <ChevronRight className="w-4 h-4 text-slate-400" />
                      </span>
                      <div className="flex items-center gap-2 text-xs tabular-nums">
                        <span className="font-bold text-emerald-700 bg-emerald-50 px-2 py-0.5 rounded">
                          {row.presentPercent.toFixed(1)}% Hadir
                        </span>
                        <span className="font-bold text-indigo-700 bg-indigo-50 px-2 py-0.5 rounded">
                          Rata: {row.gradedCount > 0 ? row.avgScore.toFixed(1) : '-'}
                        </span>
                      </div>
                    </div>
                    <div className="flex flex-wrap items-center gap-x-3 gap-y-1 text-[11px] text-slate-500 tabular-nums">
                      <span>{row.studentCount} siswa</span>
                      <span>{row.journalCount} jurnal</span>
                      <span>
                        H:{row.counts.H} · S:{row.counts.S} · I:{row.counts.I} · A:{row.counts.A} · D:{row.counts.D}
                      </span>
                    </div>
                  </button>
                ))
              )}
            </div>

            {/* Desktop Table Rekap Kelas (>= 768px) */}
            <div className="hidden md:block overflow-x-auto max-h-[380px] table-scroll">
              <table className="w-full text-left border-collapse text-sm">
                <thead className="sticky top-0 z-10 bg-slate-100 text-slate-700 text-xs font-semibold border-b border-slate-200">
                  <tr>
                    <th className="px-4 py-3 whitespace-nowrap">Kelas</th>
                    <th className="px-4 py-3 text-right whitespace-nowrap">Siswa</th>
                    <th className="px-4 py-3 text-right whitespace-nowrap">Jurnal</th>
                    <th className="px-4 py-3 text-right whitespace-nowrap">H</th>
                    <th className="px-4 py-3 text-right whitespace-nowrap">S</th>
                    <th className="px-4 py-3 text-right whitespace-nowrap">I</th>
                    <th className="px-4 py-3 text-right whitespace-nowrap">A</th>
                    <th className="px-4 py-3 text-right whitespace-nowrap">D</th>
                    <th className="px-4 py-3 text-right whitespace-nowrap">% Hadir</th>
                    <th className="px-4 py-3 text-right whitespace-nowrap">Rata-rata Nilai</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 text-slate-700">
                  {classSummaries.length === 0 ? (
                    <tr>
                      <td colSpan={10} className="px-4 py-8 text-center text-sm text-slate-500">
                        Belum ada kelas terdaftar. Tambahkan kelas di Pengaturan atau impor data siswa.
                      </td>
                    </tr>
                  ) : (
                    classSummaries.map((row) => (
                      <tr
                        key={row.className}
                        onClick={() => setSelectedClassDetail(row.className)}
                        className="hover:bg-indigo-50/50 transition-colors cursor-pointer group"
                      >
                        <td className="px-4 py-3 font-semibold text-slate-900 whitespace-nowrap">
                          <button
                            type="button"
                            onClick={(e) => {
                              e.stopPropagation();
                              setSelectedClassDetail(row.className);
                            }}
                            className="inline-flex items-center gap-1.5 font-semibold text-slate-900 group-hover:text-indigo-700 hover:underline underline-offset-2"
                          >
                            <span>{row.className}</span>
                            <ChevronRight className="w-3.5 h-3.5 text-slate-400 group-hover:text-indigo-600" />
                          </button>
                        </td>
                        <td className="px-4 py-3 text-right tabular-nums">{row.studentCount}</td>
                        <td className="px-4 py-3 text-right tabular-nums">{row.journalCount}</td>
                        <td className="px-4 py-3 text-right tabular-nums text-emerald-700 font-medium">{row.counts.H}</td>
                        <td className="px-4 py-3 text-right tabular-nums text-amber-700">{row.counts.S}</td>
                        <td className="px-4 py-3 text-right tabular-nums text-sky-700">{row.counts.I}</td>
                        <td className="px-4 py-3 text-right tabular-nums text-rose-700">{row.counts.A}</td>
                        <td className="px-4 py-3 text-right tabular-nums text-violet-700">{row.counts.D}</td>
                        <td className="px-4 py-3 text-right tabular-nums font-semibold text-slate-900">
                          {row.presentPercent.toFixed(1)}%
                        </td>
                        <td className="px-4 py-3 text-right tabular-nums font-semibold text-indigo-700">
                          {row.gradedCount > 0 ? row.avgScore.toFixed(1) : '-'}
                        </td>
                      </tr>
                    ))
                  )}
                </tbody>
              </table>
            </div>
          </>
        )}
      </section>

      {/* Row 7: Expandable Kegiatan Mengajar Terbaru */}
      <section className={`rounded-[24px] overflow-hidden ${cardSurface}`}>
        <div
          className={`px-5 py-4 space-y-3 ${
            latestJournalsExpanded ? 'border-b border-slate-200 dark:border-slate-800' : ''
          }`}
        >
          <div className="flex flex-wrap items-center justify-between gap-3">
            <button
              type="button"
              onClick={() => setLatestJournalsExpanded((prev) => !prev)}
              aria-expanded={latestJournalsExpanded}
              className="flex items-center justify-between gap-3 text-left flex-1 min-w-0 group"
            >
              <div className="min-w-0">
                <div className="flex flex-wrap items-center gap-2">
                  <h3 className="font-display text-sm font-bold text-black dark:text-white group-hover:text-[#6b4ce6] transition-colors">
                    Kegiatan Mengajar Terbaru
                  </h3>
                  <span className="text-xs text-slate-500 tabular-nums">
                    · {latestJournals.length} pertemuan
                  </span>
                </div>
                <p className="text-xs text-slate-500 mt-0.5">
                  Riwayat pertemuan KBM terakhir dengan akses cepat Edit, Duplikat, Hapus &amp; Ekspor
                </p>
              </div>
              <span className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-full border border-indigo-100 dark:border-slate-700 bg-[#faf8fd] dark:bg-slate-800 group-hover:bg-indigo-50 text-xs font-semibold text-slate-700 dark:text-slate-200 whitespace-nowrap shrink-0 transition-colors">
                <span>{latestJournalsExpanded ? 'Ciutkan' : 'Tampilkan'}</span>
                <ChevronDown
                  className={`w-4 h-4 text-slate-500 transition-transform duration-150 ${
                    latestJournalsExpanded ? 'rotate-180' : ''
                  }`}
                />
              </span>
            </button>
            <button
              type="button"
              onClick={() => onNavigate('journal')}
              className="text-xs font-semibold text-[#6b4ce6] hover:underline whitespace-nowrap shrink-0"
            >
              Lihat Semua Jurnal
            </button>
          </div>

          {latestJournalsExpanded && (
            <div className="flex flex-wrap items-center justify-between gap-2 pt-2 border-t border-slate-100">
              <span className="text-xs text-slate-500">
                {selectedLatestIds.size > 0
                  ? `${selectedLatestIds.size} jurnal dipilih`
                  : `Menampilkan ${latestJournals.length} pertemuan terbaru`}
              </span>
              <TableExportToolbar
                selectedCount={caps.canWriteJournals ? deletableLatestIds.length : 0}
                onDeleteSelected={
                  caps.canWriteJournals && deletableLatestIds.length > 0
                    ? handleBulkDeleteLatest
                    : undefined
                }
                onExportXlsx={() => {
                  const { headers, rows } = buildLatestDataset();
                  exportRowsToXlsx('Jurnal Terbaru', headers, rows, `Jurnal_Terbaru_${getTodayISO()}.xlsx`);
                  onToast('success', 'Jurnal terbaru diekspor ke XLSX.');
                }}
                onExportXls={() => {
                  const { headers, rows } = buildLatestDataset();
                  exportRowsToXls('Jurnal Terbaru', headers, rows, `Jurnal_Terbaru_${getTodayISO()}.xls`);
                  onToast('success', 'Jurnal terbaru diekspor ke XLS.');
                }}
                onExportWord={(cfg) => {
                  const { headers, rows } = buildLatestDataset();
                  exportDatasetToWordDoc({
                    db: scopedDb,
                    title: 'KEGIATAN MENGAJAR TERBARU',
                    subtitle: `TA ${session.academicYear} · Semester ${session.semester}`,
                    headers,
                    rows,
                    filename: `Jurnal_Terbaru_${getTodayISO()}.doc`,
                    orientation: cfg.orientation,
                    paperSize: cfg.paperSize,
                  });
                  onToast('success', 'Dokumen Word (.doc) diunduh.');
                }}
                onExportPdf={(cfg) => {
                  const { headers, rows } = buildLatestDataset();
                  exportDatasetToPdf({
                    db: scopedDb,
                    title: 'KEGIATAN MENGAJAR TERBARU',
                    subtitle: `TA ${session.academicYear} · Semester ${session.semester}`,
                    headers,
                    rows,
                    filename: `Jurnal_Terbaru_${getTodayISO()}.pdf`,
                    orientation: cfg.orientation,
                    paperSize: cfg.paperSize,
                  });
                  onToast('success', 'Dokumen PDF diunduh.');
                }}
                onPrint={(cfg) => {
                  const { headers, rows } = buildLatestDataset();
                  printDatasetExact({
                    db: scopedDb,
                    title: 'KEGIATAN MENGAJAR TERBARU',
                    subtitle: `TA ${session.academicYear} · Semester ${session.semester}`,
                    headers,
                    rows,
                    orientation: cfg.orientation,
                    paperSize: cfg.paperSize,
                  });
                  onToast('info', 'Menyiapkan tampilan cetak jurnal terbaru...');
                }}
              />
            </div>
          )}
        </div>

        {latestJournalsExpanded && (
          <>
            {/* Mobile Cards Jurnal Terbaru (< 768px) */}
            <div className="md:hidden">
              {latestJournals.length === 0 ? (
                <div className="px-4 py-10 text-center text-sm text-slate-500">
                  Belum ada catatan jurnal pada periode ini sesuai lingkup peran Anda.
                </div>
              ) : (
                <div className="divide-y divide-slate-100 dark:divide-slate-800">
                  <div className="px-4 py-2.5 bg-slate-50 dark:bg-slate-800/40 flex items-center justify-between gap-2">
                    <label className="inline-flex items-center gap-2 text-xs font-semibold text-slate-700 dark:text-slate-200 cursor-pointer min-h-[36px]">
                      <input
                        type="checkbox"
                        checked={
                          latestJournals.length > 0 &&
                          latestJournals.every((j) => selectedLatestIds.has(j.id))
                        }
                        onChange={toggleSelectAllLatest}
                        aria-label="Pilih semua jurnal terbaru"
                        className="rounded border-slate-300 text-indigo-600 focus:ring-indigo-600 w-4 h-4"
                      />
                      <span>Pilih semua ({latestJournals.length})</span>
                    </label>
                  </div>
                  {latestJournals.map((j) => {
                    const sum = summarizeJournalRow(j);
                    const checked = selectedLatestIds.has(j.id);
                    const canEditRow = caps.canWriteJournals && roleScope.canWriteJournalFor(j.className, j.subject);
                    return (
                      <div key={j.id} className={`p-4 space-y-2.5 ${checked ? 'bg-indigo-50/40' : ''}`}>
                        <div className="flex items-start gap-2.5">
                          <input
                            type="checkbox"
                            checked={checked}
                            onChange={() => toggleSelectLatest(j.id)}
                            aria-label={`Pilih jurnal ${j.topic}`}
                            className="mt-1 rounded border-slate-300 text-indigo-600 focus:ring-indigo-600 w-4 h-4 shrink-0"
                          />
                          <div className="min-w-0 flex-1">
                            <div className="flex flex-wrap items-center gap-1.5 text-[11px]">
                              <span className="font-bold text-slate-900 dark:text-white tabular-nums">
                                {formatShortDateId(j.date)}
                              </span>
                              <span className="px-1.5 py-0.5 rounded bg-slate-100 text-slate-600 font-semibold tabular-nums">
                                Jam {j.jamKe}
                              </span>
                              <span className="px-2 py-0.5 rounded bg-indigo-50 text-indigo-700 font-bold">
                                {j.className}
                              </span>
                            </div>
                            <p className="text-xs font-semibold text-indigo-700 mt-1">{j.subject}</p>
                            <p className="text-sm font-bold text-slate-900 dark:text-white mt-0.5">{j.topic}</p>
                            <p className="text-[11px] text-slate-500 tabular-nums mt-1">
                              H:{sum.counts.H} · S:{sum.counts.S} · I:{sum.counts.I} · A:{sum.counts.A} · D:{sum.counts.D}
                            </p>
                          </div>
                        </div>
                        {caps.canWriteJournals && canEditRow && (
                          <div className="flex flex-wrap items-center gap-2 pt-1">
                            <button
                              type="button"
                              onClick={() => onEditJournal(j)}
                              className="app-pressable flex-1 min-w-[85px] min-h-[44px] px-3 py-2 rounded-lg border border-slate-200 text-xs font-semibold text-slate-700 hover:bg-slate-100 inline-flex items-center justify-center gap-1.5"
                            >
                              <Pencil className="w-3.5 h-3.5" />
                              <span>Edit</span>
                            </button>
                            <button
                              type="button"
                              onClick={() => onDuplicateJournal(j)}
                              className="app-pressable flex-1 min-w-[95px] min-h-[44px] px-3 py-2 rounded-lg border border-indigo-200 text-xs font-semibold text-indigo-700 bg-indigo-50/60 hover:bg-indigo-100 inline-flex items-center justify-center gap-1.5"
                            >
                              <Copy className="w-3.5 h-3.5" />
                              <span>Duplikat</span>
                            </button>
                            <button
                              type="button"
                              onClick={() => handleSingleDeleteLatest(j)}
                              className="app-pressable min-h-[44px] px-3.5 py-2 rounded-lg border border-rose-200 text-xs font-semibold text-rose-700 hover:bg-rose-50 inline-flex items-center justify-center gap-1.5"
                            >
                              <Trash2 className="w-3.5 h-3.5" />
                              <span>Hapus</span>
                            </button>
                          </div>
                        )}
                      </div>
                    );
                  })}
                </div>
              )}
            </div>

            {/* Desktop Table Jurnal Terbaru (>= 768px) */}
            <div className="hidden md:block overflow-x-auto max-h-[420px] table-scroll">
              <table className="w-full text-left border-collapse text-sm">
                <thead className="sticky top-0 z-10 bg-slate-100 text-slate-700 text-xs font-semibold border-b border-slate-200">
                  <tr>
                    <th className="px-4 py-3 w-10 text-center">
                      <input
                        type="checkbox"
                        checked={
                          latestJournals.length > 0 &&
                          latestJournals.every((j) => selectedLatestIds.has(j.id))
                        }
                        onChange={toggleSelectAllLatest}
                        aria-label="Pilih semua jurnal terbaru"
                        className="rounded border-slate-300 text-indigo-600 focus:ring-indigo-600"
                      />
                    </th>
                    <th className="px-4 py-3 whitespace-nowrap">Tanggal</th>
                    <th className="px-4 py-3 whitespace-nowrap">Jam</th>
                    <th className="px-4 py-3 whitespace-nowrap">Kelas</th>
                    <th className="px-4 py-3 whitespace-nowrap">Mata Pelajaran</th>
                    <th className="px-4 py-3 min-w-[220px]">Materi Pokok</th>
                    <th className="px-4 py-3 whitespace-nowrap text-right">Presensi</th>
                    {caps.canWriteJournals && (
                      <th className="px-4 py-3 whitespace-nowrap text-right">Aksi</th>
                    )}
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 text-slate-700">
                  {latestJournals.length === 0 ? (
                    <tr>
                      <td colSpan={caps.canWriteJournals ? 8 : 7} className="px-4 py-10 text-center text-sm text-slate-500">
                        Belum ada catatan jurnal pada periode ini sesuai lingkup peran Anda.
                      </td>
                    </tr>
                  ) : (
                    latestJournals.map((j) => {
                      const sum = summarizeJournalRow(j);
                      const checked = selectedLatestIds.has(j.id);
                      const canEditRow = caps.canWriteJournals && roleScope.canWriteJournalFor(j.className, j.subject);
                      return (
                        <tr key={j.id} className={`hover:bg-slate-50/80 transition-colors ${checked ? 'bg-indigo-50/40' : ''}`}>
                          <td className="px-4 py-3 text-center">
                            <input
                              type="checkbox"
                              checked={checked}
                              onChange={() => toggleSelectLatest(j.id)}
                              aria-label={`Pilih jurnal ${j.topic}`}
                              className="rounded border-slate-300 text-indigo-600 focus:ring-indigo-600"
                            />
                          </td>
                          <td className="px-4 py-3 whitespace-nowrap tabular-nums text-slate-900 font-medium">
                            {formatShortDateId(j.date)}
                          </td>
                          <td className="px-4 py-3 whitespace-nowrap tabular-nums text-slate-600">
                            {j.jamKe}
                          </td>
                          <td className="px-4 py-3 whitespace-nowrap font-semibold text-slate-900">
                            {j.className}
                          </td>
                          <td className="px-4 py-3 whitespace-nowrap text-slate-700">
                            {j.subject}
                          </td>
                          <td className="px-4 py-3 text-slate-700">{j.topic}</td>
                          <td className="px-4 py-3 whitespace-nowrap text-right tabular-nums text-xs text-slate-600">
                            H:{sum.counts.H} · S:{sum.counts.S} · I:{sum.counts.I} · A:{sum.counts.A} · D:{sum.counts.D}
                          </td>
                          {caps.canWriteJournals && (
                            <td className="px-4 py-3 whitespace-nowrap text-right">
                              {canEditRow ? (
                                <div className="inline-flex items-center gap-1.5">
                                  <button
                                    type="button"
                                    onClick={() => onEditJournal(j)}
                                    className="px-2.5 py-1.5 rounded-md border border-slate-200 text-xs font-medium text-slate-700 hover:bg-slate-100 transition-colors inline-flex items-center gap-1"
                                    title="Edit jurnal ini"
                                  >
                                    <Pencil className="w-3.5 h-3.5" />
                                    Edit
                                  </button>
                                  <button
                                    type="button"
                                    onClick={() => onDuplicateJournal(j)}
                                    className="px-2.5 py-1.5 rounded-md border border-indigo-200 text-xs font-medium text-indigo-700 bg-indigo-50/60 hover:bg-indigo-100 transition-colors inline-flex items-center gap-1"
                                    title="Duplikat jurnal ini"
                                  >
                                    <Copy className="w-3.5 h-3.5" />
                                    Duplikat
                                  </button>
                                  <button
                                    type="button"
                                    onClick={() => handleSingleDeleteLatest(j)}
                                    className="px-2.5 py-1.5 rounded-md border border-rose-200 text-xs font-medium text-rose-700 hover:bg-rose-50 transition-colors inline-flex items-center gap-1"
                                    title="Hapus jurnal ini"
                                  >
                                    <Trash2 className="w-3.5 h-3.5" />
                                    Hapus
                                  </button>
                                </div>
                              ) : (
                                <span className="text-[11px] text-slate-400">Baca-saja</span>
                              )}
                            </td>
                          )}
                        </tr>
                      );
                    })
                  )}
                </tbody>
              </table>
            </div>
          </>
        )}
      </section>

      {/* Row 8: Expandable Arsip Data Tersimpan per Semester & Tahun Ajaran */}
      <section className={`rounded-[24px] overflow-hidden ${cardSurface}`}>
        <div
          className={`px-5 py-4 ${
            archiveExpanded ? 'border-b border-slate-200 dark:border-slate-800' : ''
          }`}
        >
          <button
            type="button"
            onClick={() => setArchiveExpanded((prev) => !prev)}
            aria-expanded={archiveExpanded}
            className="w-full flex items-center justify-between gap-3 text-left group"
          >
            <div className="min-w-0">
              <div className="flex flex-wrap items-center gap-2">
                <Archive className="w-4 h-4 text-[#7c5dfa] shrink-0" />
                <h3 className="font-display text-sm font-bold text-black dark:text-white group-hover:text-[#6b4ce6] transition-colors">
                  Arsip Data Tersimpan per Semester &amp; Tahun Ajaran
                </h3>
                <span className="text-xs text-slate-500 tabular-nums">
                  · {periodArchiveRows.length} periode
                </span>
              </div>
              <p className="text-xs text-slate-500 mt-0.5">
                Seluruh data siswa, guru, master kelas/mapel, jurnal, jadwal, dan nilai tiap semester tersimpan terpisah di database
              </p>
            </div>
            <span className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-full border border-indigo-100 dark:border-slate-700 bg-[#faf8fd] dark:bg-slate-800 group-hover:bg-indigo-50 text-xs font-semibold text-slate-700 dark:text-slate-200 whitespace-nowrap shrink-0 transition-colors">
              <span>{archiveExpanded ? 'Ciutkan' : 'Tampilkan'}</span>
              <ChevronDown
                className={`w-4 h-4 text-slate-500 transition-transform duration-150 ${
                  archiveExpanded ? 'rotate-180' : ''
                }`}
              />
            </span>
          </button>
        </div>
        {archiveExpanded && (
          <>
            {/* Mobile Cards Arsip Periode (< 768px) */}
            <div className="md:hidden divide-y divide-slate-100 dark:divide-slate-800">
              {periodArchiveRows.map((row) => {
                const isActive =
                  row.academicYear === session.academicYear && row.semester === session.semester;
                return (
                  <div
                    key={`${row.academicYear}-${row.semester}`}
                    className={`p-4 space-y-2.5 ${isActive ? 'bg-indigo-50/60' : ''}`}
                  >
                    <div className="flex items-center justify-between gap-2">
                      <div>
                        <p className="text-sm font-bold text-slate-900 dark:text-white">
                          TA {row.academicYear} · Semester {row.semester}
                        </p>
                      </div>
                      {isActive ? (
                        <span className="inline-block px-2.5 py-1 rounded-md bg-indigo-600 text-white text-xs font-semibold">
                          Periode Aktif
                        </span>
                      ) : onChangePeriod ? (
                        <button
                          type="button"
                          onClick={() => onChangePeriod(row.academicYear, row.semester)}
                          className="app-pressable min-h-[40px] px-3 py-1.5 rounded-lg border border-indigo-200 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 text-xs font-semibold"
                        >
                          Buka Periode
                        </button>
                      ) : (
                        <span className="text-xs text-slate-400">Tersimpan</span>
                      )}
                    </div>
                    <div className="grid grid-cols-3 gap-2 text-[11px] text-slate-600 tabular-nums">
                      <span>Siswa: <strong>{row.studentCount}</strong></span>
                      <span>Guru: <strong>{row.teacherCount}</strong></span>
                      <span>Jadwal: <strong>{row.scheduleCount}</strong></span>
                      <span>Jurnal: <strong>{row.journalCount}</strong></span>
                      <span className="col-span-2">Nilai Terisi: <strong>{row.gradeCount}</strong></span>
                    </div>
                  </div>
                );
              })}
            </div>

            {/* Desktop Table Arsip Periode (>= 768px) */}
            <div className="hidden md:block overflow-x-auto max-h-[360px] table-scroll">
              <table className="w-full text-left border-collapse text-sm">
                <thead className="sticky top-0 z-10 bg-slate-100 text-slate-700 text-xs font-semibold border-b border-slate-200">
                  <tr>
                    <th className="px-4 py-3 whitespace-nowrap">Tahun Ajaran</th>
                    <th className="px-4 py-3 whitespace-nowrap">Semester</th>
                    <th className="px-4 py-3 text-right whitespace-nowrap">Siswa</th>
                    <th className="px-4 py-3 text-right whitespace-nowrap">Guru</th>
                    <th className="px-4 py-3 text-right whitespace-nowrap">Jadwal</th>
                    <th className="px-4 py-3 text-right whitespace-nowrap">Jurnal</th>
                    <th className="px-4 py-3 text-right whitespace-nowrap">Nilai Terisi</th>
                    <th className="px-4 py-3 text-right whitespace-nowrap">Status / Aksi</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 text-slate-700">
                  {periodArchiveRows.map((row) => {
                    const isActive =
                      row.academicYear === session.academicYear && row.semester === session.semester;
                    return (
                      <tr
                        key={`${row.academicYear}-${row.semester}`}
                        className={isActive ? 'bg-indigo-50/60' : 'hover:bg-slate-50/80 transition-colors'}
                      >
                        <td className="px-4 py-3 font-semibold text-slate-900 whitespace-nowrap">
                          {row.academicYear}
                        </td>
                        <td className="px-4 py-3 whitespace-nowrap">{row.semester}</td>
                        <td className="px-4 py-3 text-right tabular-nums">{row.studentCount}</td>
                        <td className="px-4 py-3 text-right tabular-nums">{row.teacherCount}</td>
                        <td className="px-4 py-3 text-right tabular-nums">{row.scheduleCount}</td>
                        <td className="px-4 py-3 text-right tabular-nums">{row.journalCount}</td>
                        <td className="px-4 py-3 text-right tabular-nums">{row.gradeCount}</td>
                        <td className="px-4 py-3 text-right whitespace-nowrap">
                          {isActive ? (
                            <span className="inline-block px-2.5 py-1 rounded-md bg-indigo-600 text-white text-xs font-semibold">
                              Periode Aktif
                            </span>
                          ) : onChangePeriod ? (
                            <button
                              type="button"
                              onClick={() => onChangePeriod(row.academicYear, row.semester)}
                              className="px-2.5 py-1 rounded-md border border-indigo-200 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 text-xs font-semibold"
                            >
                              Buka Periode
                            </button>
                          ) : (
                            <span className="text-xs text-slate-400">Tersimpan</span>
                          )}
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          </>
        )}
      </section>

      {/* Pop-up Informasi Detail Kelas */}
      <FormModal
        open={Boolean(selectedClassInfo)}
        onClose={() => setSelectedClassDetail(null)}
        title={selectedClassInfo ? `Informasi Kelas ${selectedClassInfo.className}` : 'Informasi Kelas'}
        subtitle={
          selectedClassInfo
            ? `TA ${session.academicYear} · Semester ${session.semester} · ${selectedClassInfo.students.length} siswa (${selectedClassInfo.maleCount} L / ${selectedClassInfo.femaleCount} P)`
            : undefined
        }
        maxWidthClass="max-w-4xl"
      >
        {selectedClassInfo && (
          <div className="p-4 sm:p-5 space-y-5">
            {/* Ringkasan Statistik Kelas */}
            <div className="grid grid-cols-2 sm:grid-cols-4 gap-3">
              <div className="rounded-xl border border-slate-200 bg-slate-50 p-3.5">
                <p className="text-xs font-medium text-slate-500">Total Siswa</p>
                <p className="mt-1 text-xl font-extrabold text-slate-900 tabular-nums">
                  {selectedClassInfo.students.length}
                </p>
                <p className="mt-0.5 text-[11px] text-slate-500 tabular-nums">
                  {selectedClassInfo.maleCount} Laki-laki · {selectedClassInfo.femaleCount} Perempuan
                </p>
              </div>
              <div className="rounded-xl border border-slate-200 bg-slate-50 p-3.5">
                <p className="text-xs font-medium text-slate-500">Jurnal KBM</p>
                <p className="mt-1 text-xl font-extrabold text-slate-900 tabular-nums">
                  {selectedClassInfo.summary.journalCount}
                </p>
                <p className="mt-0.5 text-[11px] text-slate-500 tabular-nums">
                  {selectedClassInfo.subjects.length} mata pelajaran
                </p>
              </div>
              <div className="rounded-xl border border-slate-200 bg-slate-50 p-3.5">
                <p className="text-xs font-medium text-slate-500">Kehadiran (H)</p>
                <p className="mt-1 text-xl font-extrabold text-emerald-700 tabular-nums">
                  {selectedClassInfo.summary.presentPercent.toFixed(1)}%
                </p>
                <p className="mt-0.5 text-[11px] text-slate-500 tabular-nums">
                  H:{selectedClassInfo.summary.counts.H} · S:{selectedClassInfo.summary.counts.S} · I:
                  {selectedClassInfo.summary.counts.I} · A:{selectedClassInfo.summary.counts.A}
                </p>
              </div>
              <div className="rounded-xl border border-slate-200 bg-slate-50 p-3.5">
                <p className="text-xs font-medium text-slate-500">Rata-rata Nilai</p>
                <p className="mt-1 text-xl font-extrabold text-indigo-700 tabular-nums">
                  {selectedClassInfo.summary.gradedCount > 0
                    ? selectedClassInfo.summary.avgScore.toFixed(1)
                    : '-'}
                </p>
                <p className="mt-0.5 text-[11px] text-slate-500 tabular-nums">
                  {selectedClassInfo.summary.gradedCount} entri nilai
                </p>
              </div>
            </div>

            {/* Pembina & Mata Pelajaran */}
            <div className="grid grid-cols-1 sm:grid-cols-2 gap-3 text-xs">
              <div className="rounded-xl border border-slate-200 p-3.5 space-y-1">
                <p className="font-semibold text-slate-800">Wali Kelas &amp; Guru BK</p>
                <p className="text-slate-600">
                  Wali Kelas:{' '}
                  <span className="font-semibold text-slate-900">
                    {selectedClassInfo.homeroomNames.length > 0
                      ? selectedClassInfo.homeroomNames.join(', ')
                      : 'Belum diatur'}
                  </span>
                </p>
                <p className="text-slate-600">
                  Guru BK:{' '}
                  <span className="font-semibold text-slate-900">
                    {selectedClassInfo.counselorNames.length > 0
                      ? selectedClassInfo.counselorNames.join(', ')
                      : 'Belum diatur'}
                  </span>
                </p>
              </div>
              <div className="rounded-xl border border-slate-200 p-3.5 space-y-1">
                <p className="font-semibold text-slate-800">Mata Pelajaran Aktif</p>
                <p className="text-slate-600 leading-relaxed">
                  {selectedClassInfo.subjects.length > 0
                    ? selectedClassInfo.subjects.join(' · ')
                    : 'Belum ada mata pelajaran terjadwal pada kelas ini.'}
                </p>
              </div>
            </div>

            {/* Jadwal & Jurnal Terbaru */}
            <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
              <div className="rounded-xl border border-slate-200 overflow-hidden">
                <div className="px-4 py-2.5 bg-slate-50 border-b border-slate-200 flex items-center justify-between gap-2">
                  <h4 className="text-xs font-bold text-slate-800">
                    Jadwal Mengajar ({selectedClassInfo.schedules.length})
                  </h4>
                  {caps.allowedMenus.includes('schedule') && (
                    <button
                      type="button"
                      onClick={() => {
                        setSelectedClassDetail(null);
                        onNavigate('schedule');
                      }}
                      className="text-[11px] font-semibold text-indigo-600 hover:underline whitespace-nowrap"
                    >
                      Kelola Jadwal
                    </button>
                  )}
                </div>
                {selectedClassInfo.schedules.length === 0 ? (
                  <p className="p-4 text-xs text-slate-500 text-center">
                    Belum ada jadwal untuk kelas {selectedClassInfo.className}.
                  </p>
                ) : (
                  <div className="divide-y divide-slate-100 max-h-56 overflow-y-auto table-scroll">
                    {selectedClassInfo.schedules.map((sch) => (
                      <div
                        key={sch.id}
                        className="px-4 py-2.5 flex items-center justify-between gap-2 text-xs"
                      >
                        <div className="min-w-0">
                          <p className="font-semibold text-slate-900 truncate">
                            {sch.subject}
                          </p>
                          <p className="text-[11px] text-slate-500 truncate tabular-nums">
                            {sch.day} · Jam {sch.jamKe}
                            {sch.timeRange ? ` (${sch.timeRange})` : ''}
                            {sch.teacherName ? ` · ${sch.teacherName}` : ''}
                          </p>
                        </div>
                        {onStartJournalFromSchedule && caps.canWriteJournals && (
                          <button
                            type="button"
                            onClick={() => {
                              setSelectedClassDetail(null);
                              onStartJournalFromSchedule(sch);
                            }}
                            className="px-2.5 py-1 rounded-lg bg-indigo-50 hover:bg-indigo-100 text-indigo-700 text-[11px] font-semibold whitespace-nowrap shrink-0"
                          >
                            Isi Jurnal
                          </button>
                        )}
                      </div>
                    ))}
                  </div>
                )}
              </div>

              <div className="rounded-xl border border-slate-200 overflow-hidden">
                <div className="px-4 py-2.5 bg-slate-50 border-b border-slate-200 flex items-center justify-between gap-2">
                  <h4 className="text-xs font-bold text-slate-800">
                    Jurnal Terbaru ({selectedClassInfo.journals.length})
                  </h4>
                  {caps.allowedMenus.includes('journal') && (
                    <button
                      type="button"
                      onClick={() => {
                        setSelectedClassDetail(null);
                        onNavigate('journal');
                      }}
                      className="text-[11px] font-semibold text-indigo-600 hover:underline whitespace-nowrap"
                    >
                      Buka Jurnal
                    </button>
                  )}
                </div>
                {selectedClassInfo.journals.length === 0 ? (
                  <p className="p-4 text-xs text-slate-500 text-center">
                    Belum ada jurnal KBM tercatat untuk kelas {selectedClassInfo.className}.
                  </p>
                ) : (
                  <div className="divide-y divide-slate-100 max-h-56 overflow-y-auto table-scroll">
                    {selectedClassInfo.journals.map((j) => {
                      const s = summarizeJournalRow(j);
                      return (
                        <div key={j.id} className="px-4 py-2.5 text-xs space-y-0.5">
                          <div className="flex items-center justify-between gap-2">
                            <span className="font-semibold text-slate-900 truncate">
                              {j.subject} — {j.topic}
                            </span>
                            <span className="text-[11px] text-slate-500 tabular-nums shrink-0">
                              {formatShortDateId(j.date)}
                            </span>
                          </div>
                          <p className="text-[11px] text-slate-500 tabular-nums">
                            Jam {j.jamKe || '-'} · H:{s.counts.H} S:{s.counts.S} I:{s.counts.I} A:
                            {s.counts.A} D:{s.counts.D}
                          </p>
                        </div>
                      );
                    })}
                  </div>
                )}
              </div>
            </div>

            {/* Daftar Siswa Kelas */}
            <div className="rounded-xl border border-slate-200 overflow-hidden">
              <div className="px-4 py-2.5 bg-slate-50 border-b border-slate-200 flex items-center justify-between gap-2">
                <h4 className="text-xs font-bold text-slate-800">
                  Daftar Siswa Kelas {selectedClassInfo.className} ({selectedClassInfo.students.length})
                </h4>
                {caps.allowedMenus.includes('students') && (
                  <button
                    type="button"
                    onClick={() => {
                      setSelectedClassDetail(null);
                      onNavigate('students');
                    }}
                    className="text-[11px] font-semibold text-indigo-600 hover:underline whitespace-nowrap"
                  >
                    Kelola Data Siswa
                  </button>
                )}
              </div>
              {selectedClassInfo.students.length === 0 ? (
                <p className="p-4 text-xs text-slate-500 text-center">
                  Belum ada siswa terdaftar di kelas ini.
                </p>
              ) : (
                <>
                  {/* Mobile Student List (< 768px) */}
                  <div className="md:hidden divide-y divide-slate-100 max-h-60 overflow-y-auto table-scroll">
                    {selectedClassInfo.students.map((st, idx) => (
                      <div key={st.id} className="px-4 py-2.5 flex items-center justify-between gap-2 text-xs">
                        <div className="min-w-0">
                          <p className="font-semibold text-slate-900 truncate">
                            {st.absentNo || idx + 1}. {st.name}
                          </p>
                          <p className="text-[11px] font-mono-tabular text-slate-500">
                            NIS: {st.nis || '-'} · {st.gender}
                          </p>
                        </div>
                        <span className="px-2 py-0.5 rounded bg-slate-100 text-slate-700 text-[11px] font-medium shrink-0">
                          {st.status || 'Aktif'}
                        </span>
                      </div>
                    ))}
                  </div>

                  {/* Desktop Student Table (>= 768px) */}
                  <div className="hidden md:block overflow-x-auto max-h-60 table-scroll">
                    <table className="w-full text-left border-collapse text-xs">
                      <thead className="sticky top-0 bg-slate-100 text-slate-700 border-b border-slate-200">
                        <tr>
                          <th className="px-3 py-2 whitespace-nowrap">Absen</th>
                          <th className="px-3 py-2 whitespace-nowrap">NIS</th>
                          <th className="px-3 py-2 whitespace-nowrap">Nama Siswa</th>
                          <th className="px-3 py-2 whitespace-nowrap text-center">L/P</th>
                          <th className="px-3 py-2 whitespace-nowrap">Status</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-100 text-slate-700">
                        {selectedClassInfo.students.map((st, idx) => (
                          <tr key={st.id} className="hover:bg-slate-50">
                            <td className="px-3 py-2 tabular-nums text-slate-500">
                              {st.absentNo || idx + 1}
                            </td>
                            <td className="px-3 py-2 font-mono-tabular text-slate-600">
                              {st.nis || '-'}
                            </td>
                            <td className="px-3 py-2 font-medium text-slate-900">{st.name}</td>
                            <td className="px-3 py-2 text-center tabular-nums">{st.gender}</td>
                            <td className="px-3 py-2 text-slate-600">{st.status || 'Aktif'}</td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </>
              )}
            </div>

            {/* Aksi Cepat Halaman Kelas */}
            <div className="pt-2 border-t border-slate-200 flex flex-col sm:flex-row flex-wrap items-stretch sm:items-center sm:justify-end gap-2">
              {caps.allowedMenus.includes('journal') && (
                <button
                  type="button"
                  onClick={() => {
                    setSelectedClassDetail(null);
                    onNavigate('journal');
                  }}
                  className="app-pressable min-h-[44px] sm:min-h-0 px-3.5 py-2 rounded-xl border border-slate-200 hover:bg-slate-50 text-xs font-semibold text-slate-700 inline-flex items-center justify-center gap-1.5 whitespace-nowrap shrink-0"
                >
                  <BookOpen className="w-3.5 h-3.5 text-indigo-600" />
                  <span>Jurnal &amp; Absensi</span>
                </button>
              )}
              {caps.allowedMenus.includes('grades') && (
                <button
                  type="button"
                  onClick={() => {
                    setSelectedClassDetail(null);
                    onNavigate('grades');
                  }}
                  className="app-pressable min-h-[44px] sm:min-h-0 px-3.5 py-2 rounded-xl border border-slate-200 hover:bg-slate-50 text-xs font-semibold text-slate-700 inline-flex items-center justify-center gap-1.5 whitespace-nowrap shrink-0"
                >
                  <Award className="w-3.5 h-3.5 text-amber-600" />
                  <span>Nilai &amp; Matriks</span>
                </button>
              )}
              {caps.allowedMenus.includes('reports') && (
                <button
                  type="button"
                  onClick={() => {
                    setSelectedClassDetail(null);
                    onNavigate('reports');
                  }}
                  className="app-pressable min-h-[44px] sm:min-h-0 px-3.5 py-2 rounded-xl bg-indigo-600 hover:bg-indigo-700 text-white text-xs font-semibold inline-flex items-center justify-center gap-1.5 whitespace-nowrap shrink-0"
                >
                  <Printer className="w-3.5 h-3.5" />
                  <span>Laporan &amp; Cetak</span>
                </button>
              )}
            </div>
          </div>
        )}
      </FormModal>
    </div>
  );
}
