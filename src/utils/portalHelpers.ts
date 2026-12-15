import {
  AcademicCalendarCategory,
  AcademicCalendarEvent,
  AttendanceStatus,
  CoverBlockTransform,
  CoverElementId,
  CoverLayoutSettings,
  DayOfWeek,
  EffectiveDayMode,
  GradeEntry,
  GradeMatrixConfig,
  JournalEntry,
  JournalStatus,
  KopLineKey,
  KopLineStyle,
  KopSuratSettings,
  KopTextAlign,
  LessonBreakSlot,
  LessonPeriodSlot,
  PeriodMasterConfig,
  PortalDatabase,
  PrintFontFamily,
  SemesterType,
  SignatureLayoutPreset,
  SignaturePositionSettings,
  Student,
  SystemSettings,
  Teacher,
  TeachingSchedule,
} from '../types';

export const ATTENDANCE_STATUS_META: Record<
  AttendanceStatus,
  { label: string; short: string; bg: string; text: string; border: string; activeBg: string }
> = {
  H: {
    label: 'Hadir',
    short: 'H',
    bg: 'bg-emerald-50',
    text: 'text-emerald-700',
    border: 'border-emerald-300',
    activeBg: 'bg-emerald-600 text-white border-emerald-600',
  },
  S: {
    label: 'Sakit',
    short: 'S',
    bg: 'bg-amber-50',
    text: 'text-amber-700',
    border: 'border-amber-300',
    activeBg: 'bg-amber-500 text-white border-amber-500',
  },
  I: {
    label: 'Izin',
    short: 'I',
    bg: 'bg-sky-50',
    text: 'text-sky-700',
    border: 'border-sky-300',
    activeBg: 'bg-sky-600 text-white border-sky-600',
  },
  A: {
    label: 'Alpha',
    short: 'A',
    bg: 'bg-rose-50',
    text: 'text-rose-700',
    border: 'border-rose-300',
    activeBg: 'bg-rose-600 text-white border-rose-600',
  },
  D: {
    label: 'Dispensasi',
    short: 'D',
    bg: 'bg-violet-50',
    text: 'text-violet-700',
    border: 'border-violet-300',
    activeBg: 'bg-violet-600 text-white border-violet-600',
  },
};

const BULAN_ID = [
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

const BULAN_SHORT = [
  'Jan',
  'Feb',
  'Mar',
  'Apr',
  'Mei',
  'Jun',
  'Jul',
  'Agu',
  'Sep',
  'Okt',
  'Nov',
  'Des',
];

export function getTodayISO(): string {
  const now = new Date();
  const y = now.getFullYear();
  const m = String(now.getMonth() + 1).padStart(2, '0');
  const d = String(now.getDate()).padStart(2, '0');
  return `${y}-${m}-${d}`;
}

const MONTH_NAME_TO_NUM: Record<string, number> = {
  jan: 1,
  januari: 1,
  january: 1,
  feb: 2,
  februari: 2,
  february: 2,
  peb: 2,
  pebruari: 2,
  mar: 3,
  maret: 3,
  march: 3,
  apr: 4,
  april: 4,
  mei: 5,
  may: 5,
  jun: 6,
  juni: 6,
  june: 6,
  jul: 7,
  juli: 7,
  july: 7,
  agu: 8,
  agt: 8,
  agust: 8,
  agustus: 8,
  aug: 8,
  august: 8,
  sep: 9,
  sept: 9,
  september: 9,
  okt: 10,
  oktober: 10,
  oct: 10,
  october: 10,
  nov: 11,
  nop: 11,
  november: 11,
  nopember: 11,
  des: 12,
  desember: 12,
  dec: 12,
  december: 12,
};

function formatIsoParts(year: number, month: number, day: number): string | null {
  if (!Number.isInteger(year) || !Number.isInteger(month) || !Number.isInteger(day)) return null;
  if (year < 1900 || year > 2100 || month < 1 || month > 12 || day < 1 || day > 31) return null;
  return `${String(year).padStart(4, '0')}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
}

export function normalizeDateToISO(raw: unknown, fallback = ''): string {
  if (raw === null || raw === undefined) return fallback;
  if (raw instanceof Date) {
    if (Number.isNaN(raw.getTime())) return fallback;
    return (
      formatIsoParts(raw.getFullYear(), raw.getMonth() + 1, raw.getDate()) || fallback
    );
  }
  if (typeof raw === 'number') {
    if (Number.isFinite(raw) && raw >= 20000 && raw <= 90000) {
      const utc = new Date(Date.UTC(1899, 11, 30) + Math.round(raw) * 86400000);
      return (
        formatIsoParts(utc.getUTCFullYear(), utc.getUTCMonth() + 1, utc.getUTCDate()) ||
        fallback
      );
    }
    return fallback;
  }

  let text = String(raw).trim();
  if (!text) return fallback;

  // Excel serial passed as string
  if (/^\d{5}(\.\d+)?$/.test(text)) {
    const serial = Number(text);
    if (Number.isFinite(serial) && serial >= 20000 && serial <= 90000) {
      const utc = new Date(Date.UTC(1899, 11, 30) + Math.round(serial) * 86400000);
      const iso = formatIsoParts(utc.getUTCFullYear(), utc.getUTCMonth() + 1, utc.getUTCDate());
      if (iso) return iso;
    }
  }

  // Strip weekday prefix e.g. "Senin, 21 Oktober 2026"
  text = text.replace(
    /^(?:senin|selasa|rabu|kamis|jumat|jum'at|sabtu|minggu|ahad|monday|tuesday|wednesday|thursday|friday|saturday|sunday)\s*,\s*/i,
    ''
  );

  // YYYY-MM-DD or YYYY/MM/DD or ISO timestamp
  const ymd = text.match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:[T\s].*)?$/);
  if (ymd) {
    const iso = formatIsoParts(Number(ymd[1]), Number(ymd[2]), Number(ymd[3]));
    if (iso) return iso;
  }

  // DD/MM/YYYY or DD-MM-YYYY or DD.MM.YYYY
  const dmy = text.match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})(?:\s.*)?$/);
  if (dmy) {
    let day = Number(dmy[1]);
    let month = Number(dmy[2]);
    const year = Number(dmy[3]);
    if (month > 12 && day <= 12) {
      const tmp = day;
      day = month;
      month = tmp;
    }
    const iso = formatIsoParts(year, month, day);
    if (iso) return iso;
  }

  // "21 Oktober 2026" or "09 Okt 2026" or "21-Okt-2026"
  const dMonthY = text.match(/^(\d{1,2})[\s,./-]+([a-zA-Z]+)[\s,./-]+(\d{2,4})(?:\s.*)?$/);
  if (dMonthY) {
    const day = Number(dMonthY[1]);
    const month = MONTH_NAME_TO_NUM[dMonthY[2].toLowerCase()];
    let year = Number(dMonthY[3]);
    if (year < 100) year += 2000;
    if (month) {
      const iso = formatIsoParts(year, month, day);
      if (iso) return iso;
    }
  }

  // "Okt 21, 2026" or "October 21 2026"
  const monthDY = text.match(/^([a-zA-Z]+)[\s,./-]+(\d{1,2})[\s,./-]+(\d{4})(?:\s.*)?$/);
  if (monthDY) {
    const month = MONTH_NAME_TO_NUM[monthDY[1].toLowerCase()];
    const day = Number(monthDY[2]);
    const year = Number(monthDY[3]);
    if (month) {
      const iso = formatIsoParts(year, month, day);
      if (iso) return iso;
    }
  }

  return fallback || text;
}

export function compareIsoDates(a: string, b: string): number {
  const na = normalizeDateToISO(a, a || '');
  const nb = normalizeDateToISO(b, b || '');
  return na.localeCompare(nb);
}

export function formatShortDateId(isoDate: string): string {
  if (!isoDate) return '-';
  const normalized = normalizeDateToISO(isoDate, isoDate);
  const parts = normalized.split('-');
  if (parts.length !== 3) return isoDate;
  const year = parts[0];
  const monthIdx = Number(parts[1]) - 1;
  const day = parts[2];
  return `${day} ${BULAN_SHORT[monthIdx] ?? parts[1]} ${year}`;
}

export function formatCompactDateId(isoDate: string): string {
  if (!isoDate) return '-';
  const normalized = normalizeDateToISO(isoDate, isoDate);
  const parts = normalized.split('-');
  if (parts.length !== 3) return isoDate;
  return `${parts[2]}/${parts[1]}`;
}

export function formatLongDateId(isoDate: string): string {
  if (!isoDate) return '-';
  const normalized = normalizeDateToISO(isoDate, isoDate);
  const parts = normalized.split('-');
  if (parts.length !== 3) return isoDate;
  const year = parts[0];
  const monthIdx = Number(parts[1]) - 1;
  const day = Number(parts[2]);
  return `${day} ${BULAN_ID[monthIdx] ?? parts[1]} ${year}`;
}

export function formatBirthPlaceDate(birthPlace?: string, birthDate?: string): string {
  const place = (birthPlace || '').trim();
  const rawDate = (birthDate || '').trim();
  const formattedDate = rawDate && rawDate !== '-' ? formatLongDateId(rawDate) : '';
  if (place && formattedDate) return `${place}, ${formattedDate}`;
  if (place) return place;
  if (formattedDate) return formattedDate;
  return '-';
}

export function summarizeAttendanceCounts(journals: JournalEntry[]) {
  const counts: Record<AttendanceStatus, number> = { H: 0, S: 0, I: 0, A: 0, D: 0 };
  let totalRecords = 0;

  journals.forEach((j) => {
    Object.values(j.attendance).forEach((rec) => {
      if (rec && counts[rec.status] !== undefined) {
        counts[rec.status] += 1;
        totalRecords += 1;
      }
    });
  });

  const presentPercent = totalRecords > 0 ? (counts.H / totalRecords) * 100 : 0;
  return { counts, totalRecords, presentPercent };
}

export function summarizeJournalRow(journal: JournalEntry) {
  const counts: Record<AttendanceStatus, number> = { H: 0, S: 0, I: 0, A: 0, D: 0 };
  let total = 0;
  Object.values(journal.attendance).forEach((rec) => {
    if (rec && counts[rec.status] !== undefined) {
      counts[rec.status] += 1;
      total += 1;
    }
  });
  return { counts, total };
}

export function getJournalStatus(
  journal: Pick<JournalEntry, 'status'> | null | undefined
): JournalStatus {
  return journal?.status === 'Direncanakan' ? 'Direncanakan' : 'Terlaksana';
}

export function isPlannedJournal(
  journal: Pick<JournalEntry, 'status'> | null | undefined
): boolean {
  return getJournalStatus(journal) === 'Direncanakan';
}

export function parseStrictDateToISO(raw: unknown): string | null {
  const parsed = normalizeDateToISO(raw, '__INVALID__');
  if (!parsed || parsed === '__INVALID__') return null;
  return /^\d{4}-\d{2}-\d{2}$/.test(parsed) ? parsed : null;
}

export function isJamKePattern(raw: unknown): boolean {
  const txt = String(raw ?? '').trim();
  if (!txt) return false;
  if (txt === '-') return true;
  return /^(?:jam\s*(?:ke-?)?\s*)?\d{1,2}(?:\s*[-–—,&]\s*\d{1,2})*$/i.test(txt);
}

export function isShiftedJournalEntry(
  journal: Pick<JournalEntry, 'jamKe' | 'className' | 'subject' | 'topic'>
): boolean {
  const parsedDateFromJam = parseStrictDateToISO(journal.jamKe);
  if (!parsedDateFromJam) return false;
  if (!isJamKePattern(journal.className)) return false;
  if (!(journal.subject || '').trim() || !(journal.topic || '').trim()) return false;
  return true;
}

export function buildRepairedJournalEntry(
  journal: JournalEntry,
  knownClasses: string[],
  knownSubjects: string[]
): JournalEntry | null {
  const parsedDate = parseStrictDateToISO(journal.jamKe);
  if (!parsedDate || !isJamKePattern(journal.className)) return null;
  const rawClass = (journal.subject || '').trim();
  const rawSubject = (journal.topic || '').trim();
  const rawTopic = (journal.activity || '').trim();
  if (!rawClass || !rawSubject) return null;

  const repairedClass = resolveCanonicalClassName(rawClass, knownClasses) || rawClass;
  const matchedSubj = knownSubjects.find(
    (s) => s.trim().toLowerCase() === rawSubject.toLowerCase()
  );
  const repairedSubject = matchedSubj || rawSubject;
  const repairedTopic = rawTopic && rawTopic !== '-' ? rawTopic : rawSubject;

  return {
    ...journal,
    date: parsedDate,
    jamKe: journal.className.trim(),
    className: repairedClass,
    subject: repairedSubject,
    topic: repairedTopic,
    activity: rawTopic && rawTopic !== '-' ? '-' : journal.activity || '-',
  };
}

export function normalizeSpecialClassMemberships(
  raw: unknown
): Record<string, string[]> {
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) return {};
  const result: Record<string, string[]> = {};
  const entries = Object.entries(raw as Record<string, unknown>).slice(0, 40);
  entries.forEach(([rawClass, rawIds]) => {
    const cls = String(rawClass || '').trim().slice(0, 64);
    if (!cls || !Array.isArray(rawIds)) return;
    const seen = new Set<string>();
    const cleanIds: string[] = [];
    for (const item of rawIds) {
      const id = String(item || '').trim().slice(0, 160);
      if (id && !seen.has(id)) {
        seen.add(id);
        cleanIds.push(id);
      }
      if (cleanIds.length >= 150) break;
    }
    result[cls] = cleanIds;
  });
  return result;
}

export function isSpecialClass(
  className: string,
  specialClassMemberships?: Record<string, string[]>
): boolean {
  if (!className || !specialClassMemberships) return false;
  return Object.entries(specialClassMemberships).some(
    ([cls, ids]) => Array.isArray(ids) && areClassNamesEquivalent(cls, className)
  );
}

export function getSpecialClassMemberIds(
  className: string,
  specialClassMemberships?: Record<string, string[]>
): string[] {
  if (!className || !specialClassMemberships) return [];
  const exact = specialClassMemberships[className];
  if (Array.isArray(exact)) return exact;
  const matchedEntry = Object.entries(specialClassMemberships).find(
    ([cls, ids]) => Array.isArray(ids) && areClassNamesEquivalent(cls, className)
  );
  return matchedEntry && Array.isArray(matchedEntry[1]) ? matchedEntry[1] : [];
}

export function getStudentsForClass(
  students: Student[],
  className: string,
  specialClassMemberships?: Record<string, string[]>
): Student[] {
  if (!className) return [];
  const specialIds = getSpecialClassMemberIds(className, specialClassMemberships);
  if (specialIds.length > 0 || isSpecialClass(className, specialClassMemberships)) {
    const idSet = new Set(specialIds);
    return students.filter(
      (s) => areClassNamesEquivalent(s.className, className) || idSet.has(s.id)
    );
  }
  return students.filter((s) => areClassNamesEquivalent(s.className, className));
}

export function getClassesForStudent(
  student: Student,
  specialClassMemberships?: Record<string, string[]>
): string[] {
  const set = new Set<string>();
  if (student.className) set.add(student.className);
  if (specialClassMemberships) {
    Object.entries(specialClassMemberships).forEach(([cls, ids]) => {
      if (Array.isArray(ids) && ids.includes(student.id)) {
        set.add(cls);
      }
    });
  }
  return Array.from(set);
}

export function computeClassSummary(
  classNames: string[],
  students: Student[],
  journals: JournalEntry[],
  grades: GradeEntry[],
  specialClassMemberships?: Record<string, string[]>
) {
  return classNames.map((cls) => {
    const classStudents = getStudentsForClass(students, cls, specialClassMemberships);
    const classJournals = journals.filter((j) => areClassNamesEquivalent(j.className, cls));
    const att = summarizeAttendanceCounts(classJournals);

    const classGrades = grades.filter(
      (g) => areClassNamesEquivalent(g.className, cls) && g.score !== null
    );
    const avgScore =
      classGrades.length > 0
        ? classGrades.reduce((sum, g) => sum + (g.score ?? 0), 0) / classGrades.length
        : 0;

    return {
      className: cls,
      studentCount: classStudents.length,
      journalCount: classJournals.length,
      counts: att.counts,
      totalAttendance: att.totalRecords,
      presentPercent: att.presentPercent,
      gradedCount: classGrades.length,
      avgScore,
    };
  });
}

export function toFirestoreSafeId(raw: string): string {
  return raw.trim().replace(/\//g, '-');
}

export function normalizeEmailId(email: string): string {
  return email.trim().toLowerCase().replace(/\//g, '');
}

function stableHashBase36(input: string): string {
  let h1 = 0x811c9dc5;
  let h2 = 0x9e3779b9;
  for (let i = 0; i < input.length; i += 1) {
    const code = input.charCodeAt(i);
    h1 ^= code;
    h1 = Math.imul(h1, 0x01000193);
    h2 ^= code + i;
    h2 = Math.imul(h2, 0x85ebca6b);
  }
  const p1 = (h1 >>> 0).toString(36).padStart(7, '0');
  const p2 = (h2 >>> 0).toString(36).padStart(7, '0');
  return `${p1}${p2}`.slice(0, 12);
}

export function makeGradeId(
  academicYear: string,
  semester: string,
  className: string,
  subject: string,
  examType: string,
  studentId: string
): string {
  const safe = (v: string) => toFirestoreSafeId(v);
  const full = `${safe(academicYear)}__${safe(semester)}__${safe(className)}__${safe(subject)}__${safe(examType)}__${safe(studentId)}`;
  if (full.length <= 160) return full;
  const hash = stableHashBase36(full);
  return `${full.slice(0, 147)}_${hash}`;
}

export const DEFAULT_EXAM_TYPES = ['Tugas', 'UH 1', 'UH 2', 'PTS', 'PAS'];

export function makeGradeMatrixId(
  academicYear: string,
  semester: string,
  className: string,
  subject: string,
  ownerEmail: string
): string {
  const safe = (v: string) => toFirestoreSafeId(v);
  const full = `mtx__${safe(academicYear)}__${safe(semester)}__${safe(className)}__${safe(subject)}__${safe(
    ownerEmail.trim().toLowerCase()
  )}`;
  if (full.length <= 160) return full;
  const hash = stableHashBase36(full);
  return `${full.slice(0, 147)}_${hash}`;
}

export function resolveGradeMatrixColumns(params: {
  gradeMatrices?: GradeMatrixConfig[];
  grades?: GradeEntry[];
  settings: Pick<SystemSettings, 'masterExamTypes'>;
  academicYear: string;
  semester: SemesterType;
  className: string;
  subject: string;
  viewerEmail?: string;
  preferredOwnerEmails?: string[];
}): {
  examTypes: string[];
  isCustom: boolean;
  config: GradeMatrixConfig | null;
} {
  const {
    gradeMatrices = [],
    grades = [],
    settings,
    academicYear,
    semester,
    className,
    subject,
    viewerEmail = '',
    preferredOwnerEmails = [],
  } = params;

  const defaultCols =
    Array.isArray(settings.masterExamTypes) && settings.masterExamTypes.length > 0
      ? settings.masterExamTypes
      : [...DEFAULT_EXAM_TYPES];

  const cleanCls = (className || '').trim();
  const cleanSubjLower = (subject || '').trim().toLowerCase();
  if (!cleanCls || !cleanSubjLower) {
    return { examTypes: [...defaultCols], isCustom: false, config: null };
  }

  const matching = gradeMatrices
    .filter(
      (m) =>
        m.academicYear === academicYear &&
        m.semester === semester &&
        m.className === cleanCls &&
        m.subject.trim().toLowerCase() === cleanSubjLower &&
        Array.isArray(m.examTypes) &&
        m.examTypes.length > 0
    )
    .sort((a, b) => (b.updatedAt || '').localeCompare(a.updatedAt || ''));

  const viewerLower = viewerEmail.trim().toLowerCase();
  const preferredSet = new Set(
    preferredOwnerEmails.map((e) => (e || '').trim().toLowerCase()).filter(Boolean)
  );

  const chosen =
    (viewerLower ? matching.find((m) => m.ownerEmail.trim().toLowerCase() === viewerLower) : undefined) ||
    (preferredSet.size > 0
      ? matching.find((m) => preferredSet.has(m.ownerEmail.trim().toLowerCase()))
      : undefined) ||
    matching[0] ||
    null;

  if (chosen) {
    const seen = new Set<string>();
    const cleanCols: string[] = [];
    chosen.examTypes.forEach((col) => {
      const clean = String(col || '').trim();
      const lower = clean.toLowerCase();
      if (clean && !seen.has(lower)) {
        seen.add(lower);
        cleanCols.push(clean);
      }
    });
    if (cleanCols.length > 0) {
      return { examTypes: cleanCols, isCustom: true, config: chosen };
    }
  }

  // Fallback to school default + any non-daily saved examType for this class/subject
  const seen = new Set<string>();
  const merged: string[] = [];
  const push = (col: string) => {
    const clean = String(col || '').trim();
    const lower = clean.toLowerCase();
    if (!clean || seen.has(lower)) return;
    seen.add(lower);
    merged.push(clean);
  };
  defaultCols.forEach(push);
  grades.forEach((g) => {
    if (
      g.academicYear === academicYear &&
      g.semester === semester &&
      g.className === cleanCls &&
      g.subject.trim().toLowerCase() === cleanSubjLower &&
      !isDailyGradeExamType(g.examType) &&
      (g.score !== null || g.note.trim() !== '' || g.marker !== 'neutral')
    ) {
      push(g.examType);
    }
  });

  return { examTypes: merged, isCustom: false, config: null };
}

export const DAILY_GRADE_PREFIX = 'Harian · ';

export function makeDailyGradeExamType(date: string, label = ''): string {
  const iso = normalizeDateToISO(date, getTodayISO());
  const cleanLabel = label.replace(/·/g, '-').replace(/\s+/g, ' ').trim();
  const base = `${DAILY_GRADE_PREFIX}${iso}`;
  if (!cleanLabel) return base;
  return `${base} · ${cleanLabel}`.slice(0, 64).trim();
}

export function parseDailyGradeExamType(
  examType: string
): { isDaily: true; date: string; label: string } | null {
  const raw = String(examType || '').trim();
  const match = raw.match(/^Harian · (\d{4}-\d{2}-\d{2})(?: · (.*))?$/);
  if (!match) return null;
  return {
    isDaily: true,
    date: match[1],
    label: (match[2] || '').trim(),
  };
}

export function isDailyGradeExamType(examType: string): boolean {
  return parseDailyGradeExamType(examType) !== null;
}

export function formatDailyGradeLabel(examType: string): string {
  const parsed = parseDailyGradeExamType(examType);
  if (!parsed) return examType;
  const dateLabel = formatShortDateId(parsed.date);
  return parsed.label ? `Harian · ${dateLabel} · ${parsed.label}` : `Harian · ${dateLabel}`;
}

export function makePeriodKey(academicYear: string, semester: SemesterType | string): string {
  const safeYear = toFirestoreSafeId(academicYear || '');
  const safeSem = semester === 'Genap' ? 'Genap' : 'Ganjil';
  return `${safeYear}__${safeSem}`;
}

export function makePeriodScopedId(
  prefix: 'st' | 'tch' | 'sch',
  academicYear: string,
  semester: SemesterType,
  baseId: string
): string {
  const periodKey = makePeriodKey(academicYear, semester);
  const rawBase = toFirestoreSafeId(baseId || '')
    .replace(/^(st|tch|sch)__[^_]+__(Ganjil|Genap)__/i, '')
    .replace(/^__+|__+$/g, '');
  const cleanBase = rawBase || stableHashBase36(`${prefix}-${Date.now()}-${Math.random()}`);
  const full = `${prefix}__${periodKey}__${cleanBase}`;
  if (full.length <= 160) return full;
  const hash = stableHashBase36(full);
  return `${full.slice(0, 147)}_${hash}`;
}

export function resolveBaselinePeriod(settings: {
  academicYear?: string;
  semester?: SemesterType;
  baselineAcademicYear?: string;
  baselineSemester?: SemesterType;
  periodConfigs?: Record<string, PeriodMasterConfig>;
}): { academicYear: string; semester: SemesterType } {
  const baseYear = (settings.baselineAcademicYear || '').trim();
  if (baseYear) {
    return {
      academicYear: baseYear,
      semester: settings.baselineSemester === 'Genap' ? 'Genap' : 'Ganjil',
    };
  }
  const configs = Object.values(settings.periodConfigs || {}).filter(
    (cfg) => cfg && cfg.academicYear
  );
  if (configs.length > 0) {
    const sorted = [...configs].sort((a, b) => {
      const yCmp = a.academicYear.localeCompare(b.academicYear);
      if (yCmp !== 0) return yCmp;
      return a.semester === b.semester ? 0 : a.semester === 'Ganjil' ? -1 : 1;
    });
    return {
      academicYear: sorted[0].academicYear,
      semester: sorted[0].semester === 'Genap' ? 'Genap' : 'Ganjil',
    };
  }
  return {
    academicYear: (settings.academicYear || getCurrentAcademicPeriod().academicYear).trim(),
    semester: settings.semester === 'Genap' ? 'Genap' : 'Ganjil',
  };
}

export function doesRecordBelongToPeriod(
  record: { academicYear?: string; semester?: SemesterType | string },
  targetAcademicYear: string,
  targetSemester: SemesterType,
  baselinePeriod: { academicYear: string; semester: SemesterType }
): boolean {
  const recYear = (record.academicYear || '').trim();
  if (recYear) {
    const recSem: SemesterType = record.semester === 'Genap' ? 'Genap' : 'Ganjil';
    return recYear === targetAcademicYear.trim() && recSem === targetSemester;
  }
  return (
    baselinePeriod.academicYear === targetAcademicYear.trim() &&
    baselinePeriod.semester === targetSemester
  );
}

export function getStudentsForPeriod(
  students: Student[],
  settings: Pick<
    SystemSettings,
    'academicYear' | 'semester' | 'baselineAcademicYear' | 'baselineSemester' | 'periodConfigs'
  >,
  targetAcademicYear: string,
  targetSemester: SemesterType
): Student[] {
  const baseline = resolveBaselinePeriod(settings);
  return students.filter((s) =>
    doesRecordBelongToPeriod(s, targetAcademicYear, targetSemester, baseline)
  );
}

export function getTeachersForPeriod(
  teachers: Teacher[],
  settings: Pick<
    SystemSettings,
    'academicYear' | 'semester' | 'baselineAcademicYear' | 'baselineSemester' | 'periodConfigs'
  >,
  targetAcademicYear: string,
  targetSemester: SemesterType
): Teacher[] {
  const baseline = resolveBaselinePeriod(settings);
  return teachers.filter((t) =>
    doesRecordBelongToPeriod(t, targetAcademicYear, targetSemester, baseline)
  );
}

export function resolvePeriodMasterConfig(
  settings: SystemSettings,
  targetAcademicYear: string,
  targetSemester: SemesterType
): PeriodMasterConfig {
  const cleanYear = (targetAcademicYear || settings.academicYear || '').trim();
  const cleanSem: SemesterType = targetSemester === 'Genap' ? 'Genap' : 'Ganjil';
  const key = makePeriodKey(cleanYear, cleanSem);
  const stored = settings.periodConfigs?.[key];
  if (stored) {
    return {
      academicYear: cleanYear,
      semester: cleanSem,
      masterClasses: Array.isArray(stored.masterClasses) ? stored.masterClasses : [],
      masterSubjects: Array.isArray(stored.masterSubjects) ? stored.masterSubjects : [],
      masterExamTypes:
        Array.isArray(stored.masterExamTypes) && stored.masterExamTypes.length > 0
          ? stored.masterExamTypes
          : [...DEFAULT_EXAM_TYPES],
      specialClassMemberships: normalizeSpecialClassMemberships(stored.specialClassMemberships),
    };
  }
  const hasAnyConfigs = Boolean(
    settings.periodConfigs && Object.keys(settings.periodConfigs).length > 0
  );
  const baseline = resolveBaselinePeriod(settings);
  const isBaselineOrGlobalActive =
    (cleanYear === baseline.academicYear && cleanSem === baseline.semester) ||
    (!hasAnyConfigs && cleanYear === settings.academicYear && cleanSem === settings.semester);

  if (isBaselineOrGlobalActive) {
    return {
      academicYear: cleanYear,
      semester: cleanSem,
      masterClasses: Array.isArray(settings.masterClasses) ? settings.masterClasses : [],
      masterSubjects: Array.isArray(settings.masterSubjects) ? settings.masterSubjects : [],
      masterExamTypes:
        Array.isArray(settings.masterExamTypes) && settings.masterExamTypes.length > 0
          ? settings.masterExamTypes
          : [...DEFAULT_EXAM_TYPES],
      specialClassMemberships: normalizeSpecialClassMemberships(settings.specialClassMemberships),
    };
  }

  return {
    academicYear: cleanYear,
    semester: cleanSem,
    masterClasses: [],
    masterSubjects: [],
    masterExamTypes: [...DEFAULT_EXAM_TYPES],
    specialClassMemberships: {},
  };
}

export function getEffectiveSettingsForPeriod(
  settings: SystemSettings,
  targetAcademicYear: string,
  targetSemester: SemesterType
): SystemSettings {
  const cfg = resolvePeriodMasterConfig(settings, targetAcademicYear, targetSemester);
  return {
    ...settings,
    masterClasses: cfg.masterClasses,
    masterSubjects: cfg.masterSubjects,
    masterExamTypes: cfg.masterExamTypes,
    specialClassMemberships: cfg.specialClassMemberships || {},
  };
}

export function getPeriodScopedDatabase(
  db: PortalDatabase,
  targetAcademicYear?: string,
  targetSemester?: SemesterType
): PortalDatabase {
  const year = (targetAcademicYear || db.session.academicYear || db.settings.academicYear).trim();
  const sem: SemesterType =
    targetSemester || (db.session.semester === 'Genap' ? 'Genap' : db.settings.semester === 'Genap' ? 'Genap' : 'Ganjil');
  return {
    ...db,
    students: getStudentsForPeriod(db.students, db.settings, year, sem),
    teachers: getTeachersForPeriod(db.teachers, db.settings, year, sem),
    settings: getEffectiveSettingsForPeriod(db.settings, year, sem),
  };
}

export function promoteClassName(className: string): {
  nextClassName: string;
  graduated: boolean;
} {
  const raw = className.trim();
  if (!raw) return { nextClassName: raw, graduated: false };

  // Match prefix Roman or Arabic grade levels followed by separator or end
  const romanMatch = raw.match(/^(XII|XI|X|IX|VIII|VII|VI|V|IV|III|II|I)(\b|[\s\-./_].*)?$/i);
  if (romanMatch) {
    const token = romanMatch[1].toUpperCase();
    const rest = romanMatch[2] || '';
    const map: Record<string, string | 'GRAD'> = {
      X: 'XI',
      XI: 'XII',
      XII: 'GRAD',
      VII: 'VIII',
      VIII: 'IX',
      IX: 'GRAD',
      I: 'II',
      II: 'III',
      III: 'IV',
      IV: 'V',
      V: 'VI',
      VI: 'GRAD',
    };
    const mapped = map[token];
    if (!mapped) return { nextClassName: raw, graduated: false };
    if (mapped === 'GRAD') return { nextClassName: raw, graduated: true };
    return { nextClassName: `${mapped}${rest}`, graduated: false };
  }

  const numMatch = raw.match(/^(12|11|10|9|8|7|6|5|4|3|2|1)(\b|[\s\-./_].*)?$/);
  if (numMatch) {
    const num = Number(numMatch[1]);
    const rest = numMatch[2] || '';
    if (num === 12 || num === 9 || num === 6) {
      return { nextClassName: raw, graduated: true };
    }
    return { nextClassName: `${num + 1}${rest}`, graduated: false };
  }

  return { nextClassName: raw, graduated: false };
}

export interface PeriodDataSummary {
  academicYear: string;
  semester: 'Ganjil' | 'Genap';
  studentCount: number;
  teacherCount: number;
  journalCount: number;
  scheduleCount: number;
  gradeCount: number;
  masterClassCount: number;
  isActive: boolean;
}

export function collectAllAcademicYears(db: {
  settings: {
    academicYear?: string;
    baselineAcademicYear?: string;
    masterAcademicYears?: string[];
    periodConfigs?: Record<string, PeriodMasterConfig>;
  };
  session?: { academicYear?: string };
  students?: { academicYear?: string }[];
  teachers?: { academicYear?: string }[];
  journals?: { academicYear?: string }[];
  schedules?: { academicYear?: string }[];
  grades?: { academicYear?: string }[];
  gradeMatrices?: { academicYear?: string }[];
}): string[] {
  const set = new Set<string>();
  (db.settings.masterAcademicYears || []).forEach((yr) => {
    const clean = (yr || '').trim();
    if (clean) set.add(clean);
  });
  if (db.settings.academicYear?.trim()) set.add(db.settings.academicYear.trim());
  if (db.settings.baselineAcademicYear?.trim()) set.add(db.settings.baselineAcademicYear.trim());
  if (db.session?.academicYear?.trim()) set.add(db.session.academicYear.trim());
  Object.values(db.settings.periodConfigs || {}).forEach((cfg) => {
    const clean = (cfg?.academicYear || '').trim();
    if (clean) set.add(clean);
  });
  (db.students || []).forEach((s) => {
    const clean = (s.academicYear || '').trim();
    if (clean) set.add(clean);
  });
  (db.teachers || []).forEach((t) => {
    const clean = (t.academicYear || '').trim();
    if (clean) set.add(clean);
  });
  (db.journals || []).forEach((j) => {
    const clean = (j.academicYear || '').trim();
    if (clean) set.add(clean);
  });
  (db.schedules || []).forEach((s) => {
    const clean = (s.academicYear || '').trim();
    if (clean) set.add(clean);
  });
  (db.grades || []).forEach((g) => {
    const clean = (g.academicYear || '').trim();
    if (clean) set.add(clean);
  });
  (db.gradeMatrices || []).forEach((m) => {
    const clean = (m.academicYear || '').trim();
    if (clean) set.add(clean);
  });
  return Array.from(set).sort((a, b) => a.localeCompare(b));
}

export function getNextAcademicYearSuggestion(years: string[]): string {
  let maxStartYear = new Date().getFullYear();
  years.forEach((yr) => {
    const match = yr.match(/^(\d{4})\/(\d{4})$/);
    if (match) {
      const start = Number(match[1]);
      if (start >= maxStartYear) {
        maxStartYear = start + 1;
      }
    }
  });
  return `${maxStartYear}/${maxStartYear + 1}`;
}

export function summarizeDataByPeriod(db: {
  settings: SystemSettings;
  session?: { academicYear?: string; semester?: 'Ganjil' | 'Genap' };
  students?: { academicYear?: string; semester?: 'Ganjil' | 'Genap' }[];
  teachers?: { academicYear?: string; semester?: 'Ganjil' | 'Genap' }[];
  journals?: { academicYear?: string; semester?: 'Ganjil' | 'Genap' }[];
  schedules?: { academicYear?: string; semester?: 'Ganjil' | 'Genap' }[];
  grades?: { academicYear?: string; semester?: 'Ganjil' | 'Genap'; score?: number | null }[];
}): PeriodDataSummary[] {
  const activeYear = (db.session?.academicYear || db.settings.academicYear || '').trim();
  const activeSem: 'Ganjil' | 'Genap' =
    db.session?.semester === 'Genap' || (!db.session?.semester && db.settings.semester === 'Genap')
      ? 'Genap'
      : 'Ganjil';
  const baseline = resolveBaselinePeriod(db.settings);

  const years = collectAllAcademicYears(db);
  const map = new Map<string, PeriodDataSummary>();

  const ensureEntry = (yr: string, sem: 'Ganjil' | 'Genap'): PeriodDataSummary => {
    const key = `${yr}__${sem}`;
    let existing = map.get(key);
    if (!existing) {
      const cfg = resolvePeriodMasterConfig(db.settings, yr, sem);
      existing = {
        academicYear: yr,
        semester: sem,
        studentCount: 0,
        teacherCount: 0,
        journalCount: 0,
        scheduleCount: 0,
        gradeCount: 0,
        masterClassCount: cfg.masterClasses.length,
        isActive: yr === activeYear && sem === activeSem,
      };
      map.set(key, existing);
    }
    return existing;
  };

  years.forEach((yr) => {
    ensureEntry(yr, 'Ganjil');
    ensureEntry(yr, 'Genap');
  });

  (db.students || []).forEach((s) => {
    const yr = (s.academicYear || baseline.academicYear).trim();
    if (!yr) return;
    const sem = s.academicYear ? (s.semester === 'Genap' ? 'Genap' : 'Ganjil') : baseline.semester;
    ensureEntry(yr, sem).studentCount += 1;
  });

  (db.teachers || []).forEach((t) => {
    const yr = (t.academicYear || baseline.academicYear).trim();
    if (!yr) return;
    const sem = t.academicYear ? (t.semester === 'Genap' ? 'Genap' : 'Ganjil') : baseline.semester;
    ensureEntry(yr, sem).teacherCount += 1;
  });

  (db.journals || []).forEach((j) => {
    const yr = (j.academicYear || activeYear).trim();
    if (!yr) return;
    const sem = j.semester === 'Genap' ? 'Genap' : 'Ganjil';
    ensureEntry(yr, sem).journalCount += 1;
  });

  (db.schedules || []).forEach((s) => {
    const yr = (s.academicYear || activeYear).trim();
    if (!yr) return;
    const sem = s.semester === 'Genap' ? 'Genap' : 'Ganjil';
    ensureEntry(yr, sem).scheduleCount += 1;
  });

  (db.grades || []).forEach((g) => {
    if (g.score === null || g.score === undefined) return;
    const yr = (g.academicYear || activeYear).trim();
    if (!yr) return;
    const sem = g.semester === 'Genap' ? 'Genap' : 'Ganjil';
    ensureEntry(yr, sem).gradeCount += 1;
  });

  return Array.from(map.values()).sort((a, b) => {
    const yearCmp = b.academicYear.localeCompare(a.academicYear);
    if (yearCmp !== 0) return yearCmp;
    return a.semester === b.semester ? 0 : a.semester === 'Genap' ? -1 : 1;
  });
}

export interface PngImageInfo {
  dataUrl: string;
  width: number;
  height: number;
}

export async function imageUrlToPngWithMeta(src: string): Promise<PngImageInfo | null> {
  if (!src) return null;
  return new Promise((resolve) => {
    const img = new Image();
    img.crossOrigin = 'anonymous';
    img.onload = () => {
      try {
        const natW = img.naturalWidth || img.width || 240;
        const natH = img.naturalHeight || img.height || 240;
        if (src.startsWith('data:image/png')) {
          resolve({ dataUrl: src, width: natW, height: natH });
          return;
        }
        const maxDim = 480;
        const scale = Math.min(1, maxDim / Math.max(natW, natH));
        const w = Math.max(1, Math.round(natW * scale));
        const h = Math.max(1, Math.round(natH * scale));
        const canvas = document.createElement('canvas');
        canvas.width = w;
        canvas.height = h;
        const ctx = canvas.getContext('2d');
        if (!ctx) {
          resolve(null);
          return;
        }
        ctx.clearRect(0, 0, w, h);
        ctx.drawImage(img, 0, 0, w, h);
        resolve({ dataUrl: canvas.toDataURL('image/png'), width: w, height: h });
      } catch {
        resolve(null);
      }
    };
    img.onerror = () => resolve(null);
    img.src = src;
  });
}

export async function imageUrlToPngDataUrl(src: string): Promise<string | null> {
  const info = await imageUrlToPngWithMeta(src);
  return info ? info.dataUrl : null;
}

export function fitContainDimensions(
  natW: number,
  natH: number,
  boxW: number,
  boxH: number
): { width: number; height: number } {
  if (natW <= 0 || natH <= 0) return { width: boxW, height: boxH };
  const ratio = Math.min(boxW / natW, boxH / natH);
  return {
    width: Math.max(1, Math.round(natW * ratio * 100) / 100),
    height: Math.max(1, Math.round(natH * ratio * 100) / 100),
  };
}

export async function compositeSignatureMediaToPng(params: {
  stampSrc?: string | null;
  stampLeftPx: number;
  stampTopPx: number;
  stampSizePx: number;
  stampWidthPx?: number;
  sigSrc?: string | null;
  sigLeftPx: number;
  sigTopPx: number;
  sigHeightPx: number;
  sigMaxWidthPx: number;
  sigWidthPx?: number;
  alignCenter?: boolean;
  boxWidthPx?: number;
  boxHeightPx?: number;
}): Promise<PngImageInfo | null> {
  const boxW = params.boxWidthPx ?? 220;
  const boxH = params.boxHeightPx ?? 72;
  const [stampInfo, sigInfo] = await Promise.all([
    params.stampSrc ? imageUrlToPngWithMeta(params.stampSrc) : Promise.resolve(null),
    params.sigSrc ? imageUrlToPngWithMeta(params.sigSrc) : Promise.resolve(null),
  ]);
  if (!stampInfo && !sigInfo) return null;

  const loadImg = (dataUrl: string) =>
    new Promise<HTMLImageElement | null>((resolve) => {
      const im = new Image();
      im.onload = () => resolve(im);
      im.onerror = () => resolve(null);
      im.src = dataUrl;
    });

  const [stampEl, sigEl] = await Promise.all([
    stampInfo ? loadImg(stampInfo.dataUrl) : Promise.resolve(null),
    sigInfo ? loadImg(sigInfo.dataUrl) : Promise.resolve(null),
  ]);

  let sigDrawW = 0;
  let sigDrawH = params.sigHeightPx;
  if (sigInfo) {
    if (params.sigWidthPx && params.sigWidthPx > 0) {
      sigDrawW = params.sigWidthPx;
      sigDrawH = params.sigHeightPx;
    } else {
      const fitted = fitContainDimensions(
        sigInfo.width,
        sigInfo.height,
        params.sigMaxWidthPx,
        params.sigHeightPx
      );
      sigDrawW = fitted.width;
      sigDrawH = fitted.height;
    }
  }

  const sigBaseX = params.alignCenter ? (boxW - sigDrawW) / 2 : 0;
  const sigDrawX = sigBaseX + params.sigLeftPx;
  const sigDrawY = (boxH - sigDrawH) / 2 + params.sigTopPx;

  let stampDrawW = 0;
  let stampDrawH = 0;
  const stampTargetW =
    params.stampWidthPx && params.stampWidthPx > 0 ? params.stampWidthPx : params.stampSizePx;
  if (stampInfo) {
    if (params.stampWidthPx && params.stampWidthPx > 0 && params.stampWidthPx !== params.stampSizePx) {
      stampDrawW = params.stampWidthPx;
      stampDrawH = params.stampSizePx;
    } else {
      const fitted = fitContainDimensions(
        stampInfo.width,
        stampInfo.height,
        stampTargetW,
        params.stampSizePx
      );
      stampDrawW = fitted.width;
      stampDrawH = fitted.height;
    }
  }
  const stampDrawX = params.stampLeftPx + (stampTargetW - stampDrawW) / 2;
  const stampDrawY = params.stampTopPx + (params.stampSizePx - stampDrawH) / 2;

  const minX = Math.min(0, stampEl ? stampDrawX : 0, sigEl ? sigDrawX : 0);
  const minY = Math.min(0, stampEl ? stampDrawY : 0, sigEl ? sigDrawY : 0);
  const maxX = Math.max(
    boxW,
    stampEl ? stampDrawX + stampDrawW : 0,
    sigEl ? sigDrawX + sigDrawW : 0
  );
  const maxY = Math.max(
    boxH,
    stampEl ? stampDrawY + stampDrawH : 0,
    sigEl ? sigDrawY + sigDrawH : 0
  );

  const outW = Math.max(1, Math.ceil(maxX - minX));
  const outH = Math.max(1, Math.ceil(maxY - minY));
  const dpr = 2;

  const canvas = document.createElement('canvas');
  canvas.width = outW * dpr;
  canvas.height = outH * dpr;
  const ctx = canvas.getContext('2d');
  if (!ctx) return null;

  ctx.scale(dpr, dpr);
  ctx.clearRect(0, 0, outW, outH);

  if (stampEl) {
    ctx.save();
    ctx.globalAlpha = 0.85;
    ctx.drawImage(stampEl, stampDrawX - minX, stampDrawY - minY, stampDrawW, stampDrawH);
    ctx.restore();
  }
  if (sigEl) {
    ctx.drawImage(sigEl, sigDrawX - minX, sigDrawY - minY, sigDrawW, sigDrawH);
  }

  return {
    dataUrl: canvas.toDataURL('image/png'),
    width: outW,
    height: outH,
  };
}

export function compressCanvasToDataUrl(
  sourceCanvas: HTMLCanvasElement,
  maxDataUrlChars = 190000
): string {
  let out = sourceCanvas.toDataURL('image/png');
  if (out.length <= maxDataUrlChars) return out;

  const scales = [1, 0.75, 0.5, 0.35];
  const qualities = [0.85, 0.7, 0.55, 0.4];

  for (const scale of scales) {
    const w = Math.max(1, Math.round(sourceCanvas.width * scale));
    const h = Math.max(1, Math.round(sourceCanvas.height * scale));
    const canvas = document.createElement('canvas');
    canvas.width = w;
    canvas.height = h;
    const ctx = canvas.getContext('2d');
    if (!ctx) continue;
    ctx.clearRect(0, 0, w, h);
    ctx.drawImage(sourceCanvas, 0, 0, w, h);

    const png = canvas.toDataURL('image/png');
    if (png.length <= maxDataUrlChars) return png;

    for (const q of qualities) {
      const webp = canvas.toDataURL('image/webp', q);
      if (webp.length <= maxDataUrlChars) return webp;
      const jpeg = canvas.toDataURL('image/jpeg', q);
      if (jpeg.length <= maxDataUrlChars) return jpeg;
    }
  }

  return '';
}

export async function compressImageFileToDataUrl(
  file: File,
  maxDimension = 480,
  maxDataUrlChars = 190000
): Promise<string> {
  const rawDataUrl = await new Promise<string>((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(typeof reader.result === 'string' ? reader.result : '');
    reader.onerror = () => reject(new Error('Gagal membaca file gambar.'));
    reader.readAsDataURL(file);
  });

  if (!rawDataUrl) return '';
  if (rawDataUrl.length <= maxDataUrlChars && !rawDataUrl.startsWith('data:image/svg+xml')) {
    return rawDataUrl;
  }

  return new Promise<string>((resolve) => {
    const img = new Image();
    img.onload = () => {
      try {
        const scale = Math.min(1, maxDimension / Math.max(img.width || 1, img.height || 1));
        const w = Math.max(1, Math.round((img.width || maxDimension) * scale));
        const h = Math.max(1, Math.round((img.height || maxDimension) * scale));
        const canvas = document.createElement('canvas');
        canvas.width = w;
        canvas.height = h;
        const ctx = canvas.getContext('2d');
        if (!ctx) {
          resolve(rawDataUrl.length <= maxDataUrlChars ? rawDataUrl : '');
          return;
        }
        ctx.clearRect(0, 0, w, h);
        ctx.drawImage(img, 0, 0, w, h);
        resolve(compressCanvasToDataUrl(canvas, maxDataUrlChars));
      } catch {
        resolve(rawDataUrl.length <= maxDataUrlChars ? rawDataUrl : '');
      }
    };
    img.onerror = () => resolve(rawDataUrl.length <= maxDataUrlChars ? rawDataUrl : '');
    img.src = rawDataUrl;
  });
}

export const DUMMY_AVATARS = {
  studentMale: '/assets/aistudio/Siswa_Putra_dd500b95.jpg',
  studentFemale: '/assets/aistudio/Siswi_Putri_972800f4.jpg',
  teacherMale: '/assets/aistudio/Guru_Putra_75beabf3.png',
  teacherFemale: '/assets/aistudio/Guru_Putri_05c5b30c.png',
  tuMale: '/assets/aistudio/TU_Purtra_a36e2763.png',
  tuFemale: '/assets/aistudio/TU_Purtri_05f16c00.png',
} as const;

export function isTuOrStaffPosition(position?: string): boolean {
  if (!position) return false;
  return /\b(tu|tata\s*usaha|staf|staff|admin|administrasi|operator|pustakawan|perpustakaan|laboran|tendik|kepegawaian|keuangan|bendahara|satpam|kebersihan)\b/i.test(
    position
  );
}

export function getStudentDummyPhoto(gender?: 'L' | 'P' | string): string {
  return gender === 'P' ? DUMMY_AVATARS.studentFemale : DUMMY_AVATARS.studentMale;
}

export function getTeacherDummyPhoto(gender?: 'L' | 'P' | string, position?: string): string {
  if (isTuOrStaffPosition(position)) {
    return gender === 'P' ? DUMMY_AVATARS.tuFemale : DUMMY_AVATARS.tuMale;
  }
  return gender === 'P' ? DUMMY_AVATARS.teacherFemale : DUMMY_AVATARS.teacherMale;
}

function unwrapSpreadsheetUrlFormula(raw: string): string {
  const trimmed = raw.trim();
  const formulaMatch = trimmed.match(/^=(?:IMAGE|HYPERLINK)\s*\(\s*["']([^"']+)["']/i);
  if (formulaMatch?.[1]) {
    return formulaMatch[1].trim();
  }
  return trimmed;
}

export function extractGoogleDriveFileId(rawUrl?: string): string | null {
  if (!rawUrl) return null;
  const cleaned = unwrapSpreadsheetUrlFormula(rawUrl);
  if (!cleaned || cleaned.startsWith('data:')) return null;

  const fileDMatch = cleaned.match(
    /(?:drive|docs)\.google\.com\/(?:a\/[^/]+\/)?file\/d\/([a-zA-Z0-9_-]{10,})/i
  );
  if (fileDMatch?.[1]) return fileDMatch[1];

  const lh3Match = cleaned.match(/lh3\.googleusercontent\.com\/d\/([a-zA-Z0-9_-]{10,})/i);
  if (lh3Match?.[1]) return lh3Match[1];

  const driveViewerMatch = cleaned.match(
    /drive\.google\.com\/drive-viewer\/([a-zA-Z0-9_-]{10,})/i
  );
  if (driveViewerMatch?.[1]) return driveViewerMatch[1];

  if (/(?:drive|docs)\.google\.com/i.test(cleaned)) {
    const queryIdMatch = cleaned.match(/[?&]id=([a-zA-Z0-9_-]{10,})/i);
    if (queryIdMatch?.[1]) return queryIdMatch[1];
  }

  return null;
}

export function isGoogleDrivePhotoUrl(rawUrl?: string): boolean {
  return Boolean(extractGoogleDriveFileId(rawUrl));
}

export function normalizePhotoInputUrl(rawUrl?: string): string {
  if (!rawUrl) return '';
  const cleaned = unwrapSpreadsheetUrlFormula(rawUrl);
  if (!cleaned) return '';
  if (cleaned.startsWith('data:image/') || cleaned.startsWith('/assets/')) {
    return cleaned;
  }
  const driveId = extractGoogleDriveFileId(cleaned);
  if (driveId) {
    return `https://drive.google.com/thumbnail?id=${driveId}&sz=w800`;
  }
  return cleaned;
}

export function getDriveImageCandidates(rawUrl?: string): string[] {
  if (!rawUrl) return [];
  const cleaned = unwrapSpreadsheetUrlFormula(rawUrl);
  if (!cleaned) return [];

  const driveId = extractGoogleDriveFileId(cleaned);
  if (driveId) {
    return [
      `https://drive.google.com/thumbnail?id=${driveId}&sz=w800`,
      `https://lh3.googleusercontent.com/d/${driveId}=w800`,
      `https://drive.google.com/uc?export=view&id=${driveId}`,
    ];
  }

  if (
    cleaned.startsWith('data:image/') ||
    cleaned.startsWith('http://') ||
    cleaned.startsWith('https://') ||
    cleaned.startsWith('/')
  ) {
    return [cleaned];
  }

  return [];
}

export const KOP_LINE_KEYS: KopLineKey[] = [
  'line1',
  'line2',
  'line3',
  'line4',
  'line5',
  'line6',
];

export const DEFAULT_KOP_LINE_STYLES: Record<KopLineKey, KopLineStyle> = {
  line1: { fontSize: 11, bold: false, italic: false, underline: false, align: 'center' },
  line2: { fontSize: 12, bold: true, italic: false, underline: false, align: 'center' },
  line3: { fontSize: 14, bold: true, italic: false, underline: false, align: 'center' },
  line4: { fontSize: 9, bold: false, italic: false, underline: false, align: 'center' },
  line5: { fontSize: 9, bold: false, italic: false, underline: false, align: 'center' },
  line6: { fontSize: 9, bold: false, italic: false, underline: false, align: 'center' },
};

const VALID_KOP_ALIGNMENTS: KopTextAlign[] = ['left', 'center', 'right', 'justify'];
const VALID_PRINT_FONTS: PrintFontFamily[] = [
  'Times New Roman',
  'Tahoma',
  'Arial',
  'Verdana',
  'Calibri',
  'Georgia',
];

export function getPrintFontCss(fontFamily?: PrintFontFamily): string {
  switch (fontFamily) {
    case 'Tahoma':
      return 'Tahoma, Geneva, sans-serif';
    case 'Arial':
      return 'Arial, Helvetica, sans-serif';
    case 'Verdana':
      return 'Verdana, Geneva, sans-serif';
    case 'Calibri':
      return 'Calibri, "Segoe UI", Arial, sans-serif';
    case 'Georgia':
      return 'Georgia, "Times New Roman", serif';
    case 'Times New Roman':
    default:
      return '"Times New Roman", Times, serif';
  }
}

export function resolveKopLineStyle(
  kop: Partial<KopSuratSettings> | undefined,
  key: KopLineKey
): KopLineStyle {
  const def = DEFAULT_KOP_LINE_STYLES[key];
  const raw = kop?.lineStyles?.[key];
  if (!raw) return { ...def };
  const rawSize = Number(raw.fontSize);
  return {
    fontSize: Number.isFinite(rawSize) ? Math.max(7, Math.min(28, Math.round(rawSize))) : def.fontSize,
    bold: typeof raw.bold === 'boolean' ? raw.bold : def.bold,
    italic: typeof raw.italic === 'boolean' ? raw.italic : def.italic,
    underline: typeof raw.underline === 'boolean' ? raw.underline : def.underline,
    align: VALID_KOP_ALIGNMENTS.includes(raw.align) ? raw.align : def.align,
  };
}

export const DEFAULT_KOP_LINE_SPACING = 1.25;

export function normalizeKopLineSpacing(value: unknown, fallback = DEFAULT_KOP_LINE_SPACING): number {
  const num = Number(value);
  if (!Number.isFinite(num)) return fallback;
  return Math.round(Math.max(0.85, Math.min(2.4, num)) * 100) / 100;
}

export function normalizeKopSurat(
  raw: Partial<KopSuratSettings> | undefined,
  fallback: KopSuratSettings
): KopSuratSettings {
  const merged = { ...fallback, ...(raw || {}) };
  const resolvedStyles: Record<KopLineKey, KopLineStyle> = {
    line1: resolveKopLineStyle(merged, 'line1'),
    line2: resolveKopLineStyle(merged, 'line2'),
    line3: resolveKopLineStyle(merged, 'line3'),
    line4: resolveKopLineStyle(merged, 'line4'),
    line5: resolveKopLineStyle(merged, 'line5'),
    line6: resolveKopLineStyle(merged, 'line6'),
  };
  return {
    ...merged,
    logoLeftSize: Math.max(
      28,
      Math.min(150, Number(merged.logoLeftSize ?? fallback.logoLeftSize ?? 72) || 72)
    ),
    logoRightSize: Math.max(
      28,
      Math.min(150, Number(merged.logoRightSize ?? fallback.logoRightSize ?? 72) || 72)
    ),
    fontFamily: VALID_PRINT_FONTS.includes(merged.fontFamily as PrintFontFamily)
      ? merged.fontFamily
      : fallback.fontFamily || 'Times New Roman',
    lineSpacing: normalizeKopLineSpacing(
      merged.lineSpacing,
      normalizeKopLineSpacing(fallback.lineSpacing, DEFAULT_KOP_LINE_SPACING)
    ),
    lineStyles: resolvedStyles,
  };
}

export function normalizeClassStrictKey(raw: unknown): string {
  return String(raw ?? '')
    .trim()
    .toLowerCase()
    .replace(/^kelas\s+/i, '')
    .replace(/[\s._/-]+/g, ' ')
    .trim();
}

export function normalizeClassLooseKey(raw: unknown): string {
  const strict = normalizeClassStrictKey(raw);
  if (!strict) return '';
  // Preserve separation when a Roman grade prefix (X, XI, XII) precedes another Roman numeral (I/V/X),
  // and preserve separation between adjacent digits (e.g. "X 1 1" vs "X 11"),
  // while equating "X E 4", "X E4", "XE4", "X-E-4", "X.E.4".
  return strict
    .replace(/^(xii|xi|x)\s+(?=[ivx]+(?:\s|$|\d))/i, '$1|')
    .replace(/(\d)\s+(?=\d)/g, '$1_')
    .replace(/\s+/g, '');
}

export function areClassNamesEquivalent(a: unknown, b: unknown): boolean {
  const rawA = String(a ?? '').trim();
  const rawB = String(b ?? '').trim();
  if (!rawA || !rawB) return rawA === rawB;
  if (rawA === rawB) return true;
  const strictA = normalizeClassStrictKey(rawA);
  const strictB = normalizeClassStrictKey(rawB);
  if (strictA === strictB) return true;
  const looseA = normalizeClassLooseKey(rawA);
  const looseB = normalizeClassLooseKey(rawB);
  return Boolean(looseA && looseA === looseB);
}

export function resolveCanonicalClassName(
  rawClass: unknown,
  knownClasses: string[]
): string {
  const cleaned = String(rawClass ?? '')
    .trim()
    .replace(/\s+/g, ' ');
  if (!cleaned) return '';
  const stripped = cleaned.replace(/^kelas\s+/i, '').trim() || cleaned;

  const exactMatch = knownClasses.find(
    (c) => c.trim() === cleaned || c.trim() === stripped
  );
  if (exactMatch) return exactMatch;

  const strictTarget = normalizeClassStrictKey(cleaned);
  const strictMatch = knownClasses.find(
    (c) => normalizeClassStrictKey(c) === strictTarget
  );
  if (strictMatch) return strictMatch;

  const looseTarget = normalizeClassLooseKey(cleaned);
  if (looseTarget) {
    const looseMatches = knownClasses.filter(
      (c) => normalizeClassLooseKey(c) === looseTarget
    );
    if (looseMatches.length > 0) return looseMatches[0];
  }

  return stripped;
}

export function compareClassNames(a: string, b: string): number {
  return (a || '').trim().localeCompare((b || '').trim(), 'id', {
    numeric: true,
    sensitivity: 'base',
  });
}

function parseAbsentSortKey(absentNo?: string): { num: number; raw: string } {
  const raw = (absentNo || '').trim();
  if (!raw) return { num: Number.MAX_SAFE_INTEGER, raw: '' };
  const match = raw.match(/^\d+/);
  if (match) {
    return { num: Number(match[0]), raw };
  }
  return { num: Number.MAX_SAFE_INTEGER - 1, raw };
}

export function compareAbsentNo(a?: string, b?: string): number {
  const ka = parseAbsentSortKey(a);
  const kb = parseAbsentSortKey(b);
  if (ka.num !== kb.num) return ka.num - kb.num;
  if (ka.raw && !kb.raw) return -1;
  if (!ka.raw && kb.raw) return 1;
  return ka.raw.localeCompare(kb.raw, 'id', { numeric: true, sensitivity: 'base' });
}

export function compareStudentsByClassAndAbsent(
  a: Pick<Student, 'className' | 'absentNo' | 'name'>,
  b: Pick<Student, 'className' | 'absentNo' | 'name'>
): number {
  return (
    compareClassNames(a.className, b.className) ||
    compareAbsentNo(a.absentNo, b.absentNo) ||
    a.name.localeCompare(b.name, 'id', { sensitivity: 'base' })
  );
}

export function getCurrentAcademicPeriod(now: Date = new Date()): {
  academicYear: string;
  semester: 'Ganjil' | 'Genap';
  masterAcademicYears: string[];
} {
  const year = now.getFullYear();
  const month = now.getMonth(); // 0 = Jan, 6 = Jul
  const startYear = month >= 6 ? year : year - 1;
  const semester: 'Ganjil' | 'Genap' = month >= 6 ? 'Ganjil' : 'Genap';
  const prevYear = `${startYear - 2}/${startYear - 1}`;
  const lastYear = `${startYear - 1}/${startYear}`;
  const currentYear = `${startYear}/${startYear + 1}`;
  const nextYear = `${startYear + 1}/${startYear + 2}`;
  return {
    academicYear: currentYear,
    semester,
    masterAcademicYears: [prevYear, lastYear, currentYear, nextYear],
  };
}

const NON_TEACHING_SUBJECT_LABELS = new Set([
  '-',
  'umum / non-mapel',
  'semua mata pelajaran',
]);

export function isNonTeachingSubjectLabel(value: string): boolean {
  const clean = (value || '').trim().toLowerCase();
  return !clean || NON_TEACHING_SUBJECT_LABELS.has(clean);
}

export function getTeacherSubjects(
  teacher: Pick<Teacher, 'subject' | 'subjects' | 'subjectClasses'>
): string[] {
  const seen = new Set<string>();
  const list: string[] = [];
  const push = (raw: string) => {
    const clean = (raw || '').trim();
    const lower = clean.toLowerCase();
    if (!clean || isNonTeachingSubjectLabel(clean) || seen.has(lower)) return;
    seen.add(lower);
    list.push(clean);
  };

  if (Array.isArray(teacher.subjects)) {
    teacher.subjects.forEach(push);
  }
  if (teacher.subjectClasses && typeof teacher.subjectClasses === 'object') {
    Object.keys(teacher.subjectClasses).forEach(push);
  }
  if (list.length === 0 && typeof teacher.subject === 'string') {
    teacher.subject.split(/[,;]+/).forEach(push);
  }
  return list;
}

export function normalizeTeacherSubjectClasses(
  subjects: string[],
  rawMap?: Record<string, string[]>
): Record<string, string[]> {
  const result: Record<string, string[]> = {};
  const subjMapLower = new Map<string, string>();
  subjects.forEach((s) => {
    const clean = s.trim();
    if (clean && !isNonTeachingSubjectLabel(clean)) {
      subjMapLower.set(clean.toLowerCase(), clean);
      result[clean] = [];
    }
  });

  if (rawMap && typeof rawMap === 'object') {
    Object.entries(rawMap).forEach(([rawSubj, rawClasses]) => {
      const cleanSubj = rawSubj.trim();
      const canonical = subjMapLower.get(cleanSubj.toLowerCase()) || cleanSubj;
      if (!canonical || isNonTeachingSubjectLabel(canonical)) return;
      if (!Array.isArray(rawClasses)) return;
      const seenCls = new Set<string>();
      const cleanedCls: string[] = [];
      rawClasses.forEach((cls) => {
        const c = String(cls || '').trim();
        const cLower = c.toLowerCase();
        if (!c || seenCls.has(cLower)) return;
        seenCls.add(cLower);
        cleanedCls.push(c);
      });
      cleanedCls.sort(compareClassNames);
      if (result[canonical] !== undefined || subjects.length === 0) {
        result[canonical] = cleanedCls;
      }
    });
  }

  return result;
}

export function getAllTeacherClasses(
  teacher: Pick<Teacher, 'subject' | 'subjects' | 'subjectClasses'>
): string[] {
  const set = new Set<string>();
  const map = teacher.subjectClasses;
  if (map && typeof map === 'object') {
    Object.values(map).forEach((arr) => {
      if (!Array.isArray(arr)) return;
      arr.forEach((cls) => {
        const clean = String(cls || '').trim();
        if (clean) set.add(clean);
      });
    });
  }
  return Array.from(set).sort(compareClassNames);
}

export function getTeacherClassesForSubject(
  teacher: Pick<Teacher, 'subjectClasses'>,
  subjectName: string
): string[] {
  const map = teacher.subjectClasses;
  if (!map || typeof map !== 'object') return [];
  const lower = subjectName.trim().toLowerCase();
  const matchedKey = Object.keys(map).find((k) => k.trim().toLowerCase() === lower);
  const rawList = matchedKey ? map[matchedKey] : undefined;
  if (!Array.isArray(rawList)) return [];
  return [...rawList].filter(Boolean).sort(compareClassNames);
}

export function formatSpecialClassTag(
  cls: string,
  specialClassMemberships?: Record<string, string[]>
): string {
  const trimmed = (cls || '').trim();
  if (!trimmed) return '';
  if (
    specialClassMemberships &&
    isSpecialClass(trimmed, specialClassMemberships) &&
    !/\(khusus\)/i.test(trimmed)
  ) {
    return `${trimmed} (Khusus)`;
  }
  return trimmed;
}

export function compactClassList(classes: string[]): string {
  const unique = Array.from(new Set(classes.map((c) => c.trim()).filter(Boolean))).sort(
    compareClassNames
  );
  if (unique.length === 0) return '';

  const parsed = unique.map((raw) => {
    const match = raw.match(/^(.*?)(\d+)$/);
    if (!match) {
      return { raw, prefix: null as string | null, num: null as number | null };
    }
    return { raw, prefix: match[1], num: Number(match[2]) };
  });

  const result: string[] = [];
  let i = 0;
  while (i < parsed.length) {
    const cur = parsed[i];
    if (cur.prefix === null || cur.num === null) {
      result.push(cur.raw);
      i += 1;
      continue;
    }

    let j = i;
    while (
      j + 1 < parsed.length &&
      parsed[j + 1].prefix === cur.prefix &&
      parsed[j + 1].num === (parsed[j].num as number) + 1
    ) {
      j += 1;
    }

    const runLen = j - i + 1;
    if (runLen >= 3) {
      result.push(`${cur.prefix}${cur.num}-${parsed[j].num}`);
      i = j + 1;
    } else {
      result.push(cur.raw);
      i += 1;
    }
  }

  return result.join(', ');
}

export function formatTeacherAssignmentsSummary(
  teacher: Pick<Teacher, 'subject' | 'subjects' | 'subjectClasses'>,
  specialClassMemberships?: Record<string, string[]>
): string {
  const subjects = getTeacherSubjects(teacher);
  if (subjects.length === 0) {
    return teacher.subject || '-';
  }
  return subjects
    .map((subj) => {
      const classes = getTeacherClassesForSubject(teacher, subj);
      if (classes.length === 0) return subj;
      const compacted = compactClassList(classes);
      const formatted = compacted
        .split(', ')
        .map((token) =>
          specialClassMemberships &&
          classes.some(
            (orig) =>
              orig.trim().toLowerCase() === token.trim().toLowerCase() &&
              isSpecialClass(orig, specialClassMemberships)
          ) &&
          !/\(khusus\)/i.test(token)
            ? `${token} (Khusus)`
            : token
        )
        .join(', ');
      return `${subj} (${formatted})`;
    })
    .join('; ');
}

export function getTeachersAssignedToClass(
  teachers: Teacher[],
  className: string
): { teacher: Teacher; subjects: string[] }[] {
  if (!(className || '').trim()) return [];
  const results: { teacher: Teacher; subjects: string[] }[] = [];
  teachers.forEach((teacher) => {
    const matchedSubjects = getTeacherSubjects(teacher).filter((subj) =>
      getTeacherClassesForSubject(teacher, subj).some((cls) =>
        areClassNamesEquivalent(cls, className)
      )
    );
    if (matchedSubjects.length > 0) {
      results.push({ teacher, subjects: matchedSubjects });
    }
  });
  return results.sort((a, b) => a.teacher.name.localeCompare(b.teacher.name, 'id'));
}

export function getSubjectsAssignedToClassFromTeachers(
  teachers: Teacher[],
  className: string,
  activeTeacher?: Teacher | null
): string[] {
  if (!(className || '').trim()) return [];

  const seen = new Set<string>();
  const list: string[] = [];
  const pushUnique = (subj: string) => {
    const clean = subj.trim();
    if (!clean || isNonTeachingSubjectLabel(clean)) return;
    const lower = clean.toLowerCase();
    if (seen.has(lower)) return;
    seen.add(lower);
    list.push(clean);
  };

  if (activeTeacher) {
    const tSubjs = getTeacherSubjects(activeTeacher).filter(
      (s) => !isNonTeachingSubjectLabel(s)
    );
    const exact = tSubjs.filter((subj) =>
      getTeacherClassesForSubject(activeTeacher, subj).some((cls) =>
        areClassNamesEquivalent(cls, className)
      )
    );
    if (exact.length > 0) {
      exact.forEach(pushUnique);
      return list;
    }
    const unrestricted = tSubjs.filter(
      (subj) => getTeacherClassesForSubject(activeTeacher, subj).length === 0
    );
    unrestricted.forEach(pushUnique);
    return list;
  }

  getTeachersAssignedToClass(teachers, className).forEach(({ subjects }) => {
    subjects.forEach(pushUnique);
  });
  return list;
}

export function resolveSubjectsForClassAndTeacher(params: {
  className: string;
  teachers: Teacher[];
  activeTeacher?: Teacher | null;
  schedules?: TeachingSchedule[];
  academicYear?: string;
  semester?: SemesterType;
  teacherNames?: string[];
  availableSubjects?: string[];
  isGuruBk?: boolean;
}): { matchedSubjects: string[]; autoSubject: string | null } {
  const targetCls = (params.className || '').trim();
  if (!targetCls) {
    return { matchedSubjects: [], autoSubject: null };
  }

  const available = params.availableSubjects || [];
  const canonicalize = (subj: string): string => {
    const clean = subj.trim();
    if (!clean) return '';
    const found = available.find((s) => s.trim().toLowerCase() === clean.toLowerCase());
    return found || clean;
  };

  const seen = new Set<string>();
  const matchedSubjects: string[] = [];
  const pushSubj = (raw: string) => {
    const clean = canonicalize(raw);
    if (!clean || isNonTeachingSubjectLabel(clean)) return;
    const lower = clean.toLowerCase();
    if (seen.has(lower)) return;
    seen.add(lower);
    matchedSubjects.push(clean);
  };

  const teacherNamesLower = new Set<string>(
    [params.activeTeacher?.name, ...(params.teacherNames || [])]
      .map((n) => (n || '').trim().toLowerCase())
      .filter(Boolean)
  );

  const matchingSchedules = (params.schedules || []).filter((sc) => {
    if (!areClassNamesEquivalent(sc.className, targetCls)) return false;
    if (params.academicYear && sc.academicYear !== params.academicYear) return false;
    if (params.semester && sc.semester !== params.semester) return false;
    if (teacherNamesLower.size > 0) {
      return teacherNamesLower.has((sc.teacherName || '').trim().toLowerCase());
    }
    return true;
  });

  if (params.activeTeacher) {
    const tSubjs = getTeacherSubjects(params.activeTeacher).filter(
      (s) => !isNonTeachingSubjectLabel(s)
    );
    const exactTeacherSubjs = tSubjs.filter((subj) =>
      getTeacherClassesForSubject(params.activeTeacher!, subj).some((cls) =>
        areClassNamesEquivalent(cls, targetCls)
      )
    );
    exactTeacherSubjs.forEach(pushSubj);
    matchingSchedules.forEach((sc) => pushSubj(sc.subject));

    if (matchedSubjects.length === 0) {
      const unrestricted = tSubjs.filter(
        (subj) => getTeacherClassesForSubject(params.activeTeacher!, subj).length === 0
      );
      unrestricted.forEach(pushSubj);
    }
  } else if (teacherNamesLower.size > 0) {
    matchingSchedules.forEach((sc) => pushSubj(sc.subject));
  } else {
    getSubjectsAssignedToClassFromTeachers(params.teachers, targetCls, null).forEach(pushSubj);
    matchingSchedules.forEach((sc) => pushSubj(sc.subject));
  }

  if (matchedSubjects.length === 0 && params.isGuruBk) {
    pushSubj('Bimbingan Konseling');
  }

  const autoSubject = matchedSubjects.length === 1 ? matchedSubjects[0] : null;
  return { matchedSubjects, autoSubject };
}

export function getTeachersAssignedToSubject(
  teachers: Teacher[],
  subjectName: string
): { teacher: Teacher; classes: string[] }[] {
  const targetLower = (subjectName || '').trim().toLowerCase();
  if (!targetLower || isNonTeachingSubjectLabel(targetLower)) return [];
  const results: { teacher: Teacher; classes: string[] }[] = [];
  teachers.forEach((teacher) => {
    const subjects = getTeacherSubjects(teacher);
    const matchedSubj = subjects.find((s) => s.trim().toLowerCase() === targetLower);
    if (matchedSubj) {
      results.push({
        teacher,
        classes: getTeacherClassesForSubject(teacher, matchedSubj),
      });
    }
  });
  return results.sort((a, b) => a.teacher.name.localeCompare(b.teacher.name, 'id'));
}

export function findTeachersForClassAndSubject(
  teachers: Teacher[],
  className: string,
  subjectName?: string
): Teacher[] {
  const clsClean = (className || '').trim();
  const subjLower = (subjectName || '').trim().toLowerCase();
  if (!clsClean && !subjLower) return [];

  if (subjLower && !isNonTeachingSubjectLabel(subjLower)) {
    const matchingSubjectTeachers = getTeachersAssignedToSubject(teachers, subjectName || '');
    if (!clsClean) {
      return matchingSubjectTeachers.map((r) => r.teacher);
    }
    const exactClassMatches = matchingSubjectTeachers
      .filter((r) => r.classes.some((c) => areClassNamesEquivalent(c, clsClean)))
      .map((r) => r.teacher);
    if (exactClassMatches.length > 0) return exactClassMatches;
    // Fallback: teachers who teach this subject without class restriction
    return matchingSubjectTeachers
      .filter((r) => r.classes.length === 0)
      .map((r) => r.teacher);
  }

  return getTeachersAssignedToClass(teachers, className).map((r) => r.teacher);
}

export function assignClassToTeacherSubject(
  teacher: Teacher,
  subjectName: string,
  className: string,
  assigned: boolean
): { teacher: Teacher; changed: boolean } {
  const cleanSubj = subjectName.trim();
  const cleanClass = className.trim();
  if (!cleanSubj || isNonTeachingSubjectLabel(cleanSubj) || !cleanClass) {
    return { teacher, changed: false };
  }

  const currentSubjects = getTeacherSubjects(teacher);
  const existingSubjKey =
    currentSubjects.find((s) => s.toLowerCase() === cleanSubj.toLowerCase()) || cleanSubj;
  const nextSubjects = currentSubjects.some((s) => s.toLowerCase() === cleanSubj.toLowerCase())
    ? currentSubjects
    : assigned
    ? [...currentSubjects, existingSubjKey]
    : currentSubjects;

  const nextMap: Record<string, string[]> = normalizeTeacherSubjectClasses(
    nextSubjects,
    teacher.subjectClasses
  );

  const curClasses = nextMap[existingSubjKey] || [];
  const hasClass = curClasses.some((c) => c.toLowerCase() === cleanClass.toLowerCase());

  if (assigned && hasClass) return { teacher, changed: false };
  if (!assigned && !hasClass) return { teacher, changed: false };

  if (assigned) {
    nextMap[existingSubjKey] = [...curClasses, cleanClass].sort(compareClassNames);
  } else {
    nextMap[existingSubjKey] = curClasses.filter(
      (c) => c.toLowerCase() !== cleanClass.toLowerCase()
    );
  }

  const finalMap = normalizeTeacherSubjectClasses(nextSubjects, nextMap);
  const updated: Teacher = {
    ...teacher,
    subjects: nextSubjects,
    subject: nextSubjects.length > 0 ? nextSubjects.join(', ') : teacher.subject || '-',
    subjectClasses: finalMap,
  };
  return { teacher: updated, changed: true };
}

export function renameClassInTeacher(
  teacher: Teacher,
  oldClassName: string,
  newClassName: string
): { teacher: Teacher; changed: boolean } {
  const oldLower = oldClassName.trim().toLowerCase();
  const cleanNew = newClassName.trim();
  if (!oldLower || !cleanNew) return { teacher, changed: false };
  const map = teacher.subjectClasses;
  if (!map || typeof map !== 'object') return { teacher, changed: false };

  let changed = false;
  const nextMap: Record<string, string[]> = {};
  Object.entries(map).forEach(([subj, list]) => {
    if (!Array.isArray(list)) return;
    nextMap[subj] = list.map((cls) => {
      if (cls.trim().toLowerCase() === oldLower) {
        changed = true;
        return cleanNew;
      }
      return cls;
    });
  });

  if (!changed) return { teacher, changed: false };
  const subjects = getTeacherSubjects(teacher);
  return {
    teacher: {
      ...teacher,
      subjectClasses: normalizeTeacherSubjectClasses(subjects, nextMap),
    },
    changed: true,
  };
}

export function removeClassFromTeacher(
  teacher: Teacher,
  className: string
): { teacher: Teacher; changed: boolean } {
  const targetLower = className.trim().toLowerCase();
  if (!targetLower || !teacher.subjectClasses) return { teacher, changed: false };

  let changed = false;
  const nextMap: Record<string, string[]> = {};
  Object.entries(teacher.subjectClasses).forEach(([subj, list]) => {
    if (!Array.isArray(list)) return;
    const filtered = list.filter((cls) => cls.trim().toLowerCase() !== targetLower);
    if (filtered.length !== list.length) changed = true;
    nextMap[subj] = filtered;
  });

  if (!changed) return { teacher, changed: false };
  const subjects = getTeacherSubjects(teacher);
  return {
    teacher: {
      ...teacher,
      subjectClasses: normalizeTeacherSubjectClasses(subjects, nextMap),
    },
    changed: true,
  };
}

export function renameSubjectInTeacher(
  teacher: Teacher,
  oldSubjectName: string,
  newSubjectName: string
): { teacher: Teacher; changed: boolean } {
  const oldLower = oldSubjectName.trim().toLowerCase();
  const cleanNew = newSubjectName.trim();
  if (!oldLower || !cleanNew || oldLower === cleanNew.toLowerCase()) {
    return { teacher, changed: false };
  }
  const currentSubjects = getTeacherSubjects(teacher);
  if (!currentSubjects.some((s) => s.toLowerCase() === oldLower)) {
    return { teacher, changed: false };
  }
  const nextSubjects = Array.from(
    new Set(currentSubjects.map((s) => (s.toLowerCase() === oldLower ? cleanNew : s)))
  );
  const rawMap: Record<string, string[]> = {};
  Object.entries(teacher.subjectClasses || {}).forEach(([subj, list]) => {
    const key = subj.toLowerCase() === oldLower ? cleanNew : subj;
    rawMap[key] = [...(rawMap[key] || []), ...(Array.isArray(list) ? list : [])];
  });
  return {
    teacher: {
      ...teacher,
      subjects: nextSubjects,
      subject: nextSubjects.length > 0 ? nextSubjects.join(', ') : teacher.subject,
      subjectClasses: normalizeTeacherSubjectClasses(nextSubjects, rawMap),
    },
    changed: true,
  };
}


export const ACADEMIC_EVENT_CATEGORY_META: Record<
  AcademicCalendarCategory,
  { label: string; badgeClass: string; dotClass: string; defaultIsHoliday: boolean }
> = {
  libur_nasional: {
    label: 'Libur Nasional / Tanggal Merah',
    badgeClass: 'bg-rose-100 text-rose-700 border-rose-200',
    dotClass: 'bg-rose-500',
    defaultIsHoliday: true,
  },
  libur_sekolah: {
    label: 'Libur Sekolah / Cuti Bersama',
    badgeClass: 'bg-orange-100 text-orange-700 border-orange-200',
    dotClass: 'bg-orange-500',
    defaultIsHoliday: true,
  },
  ujian: {
    label: 'Agenda PTS / PAS / Ujian',
    badgeClass: 'bg-amber-100 text-amber-800 border-amber-200',
    dotClass: 'bg-amber-500',
    defaultIsHoliday: false,
  },
  rapat: {
    label: 'Rapat Dewan Guru / Dinas',
    badgeClass: 'bg-violet-100 text-violet-700 border-violet-200',
    dotClass: 'bg-violet-500',
    defaultIsHoliday: false,
  },
  kegiatan: {
    label: 'Kegiatan Akademik / Sekolah',
    badgeClass: 'bg-indigo-100 text-indigo-700 border-indigo-200',
    dotClass: 'bg-indigo-500',
    defaultIsHoliday: false,
  },
};

export interface HolidayPresetItem {
  month: number; // 1-12
  day: number;   // 1-31
  title: string;
  category: AcademicCalendarCategory;
  isHoliday: boolean;
}

export const FIXED_INDONESIAN_HOLIDAY_PRESETS: HolidayPresetItem[] = [
  { month: 1, day: 1, title: 'Tahun Baru Masehi', category: 'libur_nasional', isHoliday: true },
  { month: 5, day: 1, title: 'Hari Buruh Internasional', category: 'libur_nasional', isHoliday: true },
  { month: 6, day: 1, title: 'Hari Lahir Pancasila', category: 'libur_nasional', isHoliday: true },
  { month: 8, day: 17, title: 'Hari Kemerdekaan RI', category: 'libur_nasional', isHoliday: true },
  { month: 12, day: 25, title: 'Hari Raya Natal', category: 'libur_nasional', isHoliday: true },
];

export function resolveYearForSemesterMonth(
  academicYear: string,
  semester: SemesterType,
  month: number
): number {
  const match = (academicYear || '').trim().match(/^(\d{4})\/(\d{4})$/);
  const nowYear = new Date().getFullYear();
  if (!match) return nowYear;
  const startYear = Number(match[1]);
  const endYear = Number(match[2]);
  if (semester === 'Ganjil') {
    return month >= 7 ? startYear : startYear;
  }
  return month <= 6 ? endYear : endYear;
}

export function getPresetCalendarEventsForPeriod(
  academicYear: string,
  semester: SemesterType
): Omit<AcademicCalendarEvent, 'id' | 'updatedAt'>[] {
  const results: Omit<AcademicCalendarEvent, 'id' | 'updatedAt'>[] = [];
  const match = (academicYear || '').trim().match(/^(\d{4})\/(\d{4})$/);
  const startYear = match ? Number(match[1]) : new Date().getFullYear();
  const endYear = match ? Number(match[2]) : startYear + 1;
  const targetYear = semester === 'Ganjil' ? startYear : endYear;

  FIXED_INDONESIAN_HOLIDAY_PRESETS.forEach((p) => {
    const inGanjil = p.month >= 7;
    if ((semester === 'Ganjil' && !inGanjil) || (semester === 'Genap' && inGanjil)) {
      return;
    }
    const iso = `${targetYear}-${String(p.month).padStart(2, '0')}-${String(p.day).padStart(2, '0')}`;
    results.push({
      title: `${p.title} ${targetYear}`,
      startDate: iso,
      endDate: iso,
      category: p.category,
      isHoliday: p.isHoliday,
      academicYear,
      semester,
      description: 'Hari libur nasional standar kalender Indonesia',
    });
  });

  if (semester === 'Ganjil') {
    results.push({
      title: `Penilaian Tengah Semester (PTS) Ganjil ${startYear}`,
      startDate: `${startYear}-09-21`,
      endDate: `${startYear}-09-25`,
      category: 'ujian',
      isHoliday: false,
      academicYear,
      semester,
      description: 'Estimasi pekan PTS Semester Ganjil (dapat disesuaikan tanggalnya)',
    });
    results.push({
      title: `Penilaian Akhir Semester (PAS) Ganjil ${startYear}`,
      startDate: `${startYear}-12-01`,
      endDate: `${startYear}-12-08`,
      category: 'ujian',
      isHoliday: false,
      academicYear,
      semester,
      description: 'Estimasi pekan PAS Semester Ganjil',
    });
  } else {
    results.push({
      title: `Penilaian Tengah Semester (PTS) Genap ${endYear}`,
      startDate: `${endYear}-03-09`,
      endDate: `${endYear}-03-13`,
      category: 'ujian',
      isHoliday: false,
      academicYear,
      semester,
      description: 'Estimasi pekan PTS Semester Genap (dapat disesuaikan tanggalnya)',
    });
    results.push({
      title: `Penilaian Akhir Tahun (PAT) ${endYear}`,
      startDate: `${endYear}-06-02`,
      endDate: `${endYear}-06-10`,
      category: 'ujian',
      isHoliday: false,
      academicYear,
      semester,
      description: 'Estimasi pekan PAT / SAS Semester Genap',
    });
  }

  return results;
}

export function getEventsForDate(
  events: AcademicCalendarEvent[] | undefined,
  isoDate: string,
  academicYear?: string,
  semester?: SemesterType
): AcademicCalendarEvent[] {
  if (!events || events.length === 0 || !isoDate) return [];
  const normDate = normalizeDateToISO(isoDate, isoDate);
  return events.filter((ev) => {
    if (academicYear && ev.academicYear && ev.academicYear !== academicYear) return false;
    if (semester && ev.semester && ev.semester !== semester) return false;
    const start = normalizeDateToISO(ev.startDate, ev.startDate);
    const end = normalizeDateToISO(ev.endDate || ev.startDate, ev.startDate);
    const lo = start <= end ? start : end;
    const hi = start <= end ? end : start;
    return normDate >= lo && normDate <= hi;
  });
}

export function isHolidayDate(
  events: AcademicCalendarEvent[] | undefined,
  isoDate: string,
  academicYear?: string,
  semester?: SemesterType,
  effectiveDayMode: EffectiveDayMode = '5-hari'
): { isHoliday: boolean; isWeekend: boolean; reason: string; events: AcademicCalendarEvent[] } {
  const matched = getEventsForDate(events, isoDate, academicYear, semester);
  const parts = isoDate.split('-').map(Number);
  let isWeekend = false;
  if (parts.length === 3 && !parts.some(Number.isNaN)) {
    const dt = new Date(parts[0], parts[1] - 1, parts[2]);
    const day = dt.getDay();
    isWeekend = effectiveDayMode === '6-hari' ? day === 0 : day === 0 || day === 6;
  }
  const holidayEvents = matched.filter((ev) => ev.isHoliday);
  if (holidayEvents.length > 0) {
    return {
      isHoliday: true,
      isWeekend,
      reason: holidayEvents.map((e) => e.title).join(' · '),
      events: matched,
    };
  }
  if (isWeekend) {
    return {
      isHoliday: true,
      isWeekend: true,
      reason: 'Akhir Pekan',
      events: matched,
    };
  }
  return {
    isHoliday: false,
    isWeekend: false,
    reason: '',
    events: matched,
  };
}

export function getDefaultSemesterDateRange(
  academicYear: string,
  semester: SemesterType
): { startDate: string; endDate: string } {
  const match = (academicYear || '').trim().match(/^(\d{4})\/(\d{4})$/);
  const now = new Date();
  const startY = match ? Number(match[1]) : now.getMonth() >= 6 ? now.getFullYear() : now.getFullYear() - 1;
  const endY = match ? Number(match[2]) : startY + 1;
  if (semester === 'Ganjil') {
    return { startDate: `${startY}-07-01`, endDate: `${startY}-12-31` };
  }
  return { startDate: `${endY}-01-01`, endDate: `${endY}-06-30` };
}

export interface EffectiveSchoolDaysSummary {
  startDate: string;
  endDate: string;
  totalCalendarDays: number;
  weekendDays: number;
  schoolWeekdays: number;
  holidayWeekdayCount: number;
  examDaysCount: number;
  meetingDaysCount: number;
  effectiveDays: number;
  effectivePercent: number;
  holidayDates: string[];
  eventsInRange: AcademicCalendarEvent[];
}

export function calculateEffectiveSchoolDays(params: {
  startDate: string;
  endDate: string;
  events: AcademicCalendarEvent[] | undefined;
  academicYear?: string;
  semester?: SemesterType;
  effectiveDayMode?: EffectiveDayMode;
}): EffectiveSchoolDaysSummary {
  const mode: EffectiveDayMode = params.effectiveDayMode === '6-hari' ? '6-hari' : '5-hari';
  const startIso = normalizeDateToISO(params.startDate, '');
  const endIso = normalizeDateToISO(params.endDate, '');
  if (!startIso || !endIso || startIso > endIso) {
    return {
      startDate: startIso,
      endDate: endIso,
      totalCalendarDays: 0,
      weekendDays: 0,
      schoolWeekdays: 0,
      holidayWeekdayCount: 0,
      examDaysCount: 0,
      meetingDaysCount: 0,
      effectiveDays: 0,
      effectivePercent: 0,
      holidayDates: [],
      eventsInRange: [],
    };
  }

  const [sy, sm, sd] = startIso.split('-').map(Number);
  const [ey, em, ed] = endIso.split('-').map(Number);
  const cursor = new Date(sy, sm - 1, sd);
  const endObj = new Date(ey, em - 1, ed);

  const periodEvents = (params.events || []).filter((ev) => {
    if (params.academicYear && ev.academicYear && ev.academicYear !== params.academicYear) return false;
    if (params.semester && ev.semester && ev.semester !== params.semester) return false;
    const evStart = normalizeDateToISO(ev.startDate, ev.startDate);
    const evEnd = normalizeDateToISO(ev.endDate || ev.startDate, ev.startDate);
    return evEnd >= startIso && evStart <= endIso;
  });

  let totalCalendarDays = 0;
  let weekendDays = 0;
  let schoolWeekdays = 0;
  let holidayWeekdayCount = 0;
  let examDaysCount = 0;
  let meetingDaysCount = 0;
  const holidayDates: string[] = [];

  // Safety guard max 400 days (~13 months)
  while (cursor <= endObj && totalCalendarDays < 400) {
    totalCalendarDays += 1;
    const y = cursor.getFullYear();
    const m = String(cursor.getMonth() + 1).padStart(2, '0');
    const d = String(cursor.getDate()).padStart(2, '0');
    const iso = `${y}-${m}-${d}`;
    const dow = cursor.getDay();
    const isWeekend = mode === '6-hari' ? dow === 0 : dow === 0 || dow === 6;

    if (isWeekend) {
      weekendDays += 1;
    } else {
      schoolWeekdays += 1;
      const dayEvents = periodEvents.filter((ev) => {
        const s = normalizeDateToISO(ev.startDate, ev.startDate);
        const e = normalizeDateToISO(ev.endDate || ev.startDate, ev.startDate);
        return iso >= (s <= e ? s : e) && iso <= (s <= e ? e : s);
      });
      if (dayEvents.some((ev) => ev.isHoliday)) {
        holidayWeekdayCount += 1;
        holidayDates.push(iso);
      } else {
        if (dayEvents.some((ev) => ev.category === 'ujian')) {
          examDaysCount += 1;
        }
        if (dayEvents.some((ev) => ev.category === 'rapat')) {
          meetingDaysCount += 1;
        }
      }
    }
    cursor.setDate(cursor.getDate() + 1);
  }

  const effectiveDays = Math.max(0, schoolWeekdays - holidayWeekdayCount);
  const effectivePercent =
    schoolWeekdays > 0 ? Math.round((effectiveDays / schoolWeekdays) * 1000) / 10 : 0;

  return {
    startDate: startIso,
    endDate: endIso,
    totalCalendarDays,
    weekendDays,
    schoolWeekdays,
    holidayWeekdayCount,
    examDaysCount,
    meetingDaysCount,
    effectiveDays,
    effectivePercent,
    holidayDates,
    eventsInRange: periodEvents,
  };
}

export const DEFAULT_ADMIN_EMAIL = 'rifairwansani@sma1kudus.sch.id';

export function createDefaultSettings(): SystemSettings {
  const period = getCurrentAcademicPeriod();
  return {
    academicYear: period.academicYear,
    semester: period.semester,
    effectiveDayMode: '5-hari',
    signatureLocation: 'Kudus',
    principalTitle: 'Kepala Sekolah',
    principalName: '',
    principalNip: '',
    principalSignatureImage: '',
    defaultSchoolStampImage: '',
    teacherName: 'Administrator Sekolah',
    teacherNip: '',
    schoolName: 'SMA Negeri 1 Kudus',
    email: DEFAULT_ADMIN_EMAIL,
    themeId: 'slate-indigo',
    identity: {
      webTitle: 'Portal E-Guru v10.2',
      webSubtitle: 'Administrasi Guru & Penilaian',
      sidebarTitle: 'Portal E-Guru v10.2',
      sidebarSubtitle: 'Administrasi Sekolah',
      sidebarLogo: '',
      loginTitle: 'Selamat Datang',
      loginSubtitle: 'Masuk untuk mengelola jurnal mengajar, presensi, dan penilaian siswa.',
      loginFooterNote: 'Sistem Administrasi Akademik Terpadu',
    },
    signaturePosition: {
      preset: 'kiri-kanan',
      principalX: 8,
      principalY: 0,
      teacherX: 62,
      teacherY: 0,
      showStamp: false,
      stampTarget: 'kepsek',
      principalSignatureSize: 64,
      teacherSignatureSize: 64,
      stampSize: 78,
      principalSigOffsetX: 0,
      principalSigOffsetY: 0,
      teacherSigOffsetX: 0,
      teacherSigOffsetY: 0,
      stampOffsetX: -28,
      stampOffsetY: 0,
    },
    reportPrintPreferences: {
      selectedReportTypes: ['journal', 'attendance', 'grades'],
      selectedChartTypes: ['bar_class', 'line_trend', 'doughnut_attendance', 'hbar_subject', 'pie_kkm'],
      selectedClasses: [],
      selectedSubjects: [],
      selectedTeacherId: '',
      subjectFilter: 'ALL',
      startDate: '',
      endDate: '',
      signerAccountId: '',
      showCover: true,
      coverTitle: 'JURNAL PEMBELAJARAN\nPRESENSI DAFTAR NILAI\nSISWA',
      coverTeacherLabel: 'Pengajar:',
      coverSemesterStyle: 'GASAL',
      coverExtraLines: '',
      coverLayout: normalizeCoverLayout(),
      showKop: true,
      showTtdKepsek: true,
      showTtdGuru: true,
      showSignatureImage: true,
      orientation: 'portrait',
      paperSize: 'A4',
      fontFamily: 'Times New Roman',
    },
    kopSurat: {
      line1: 'PEMERINTAH PROVINSI JAWA TENGAH',
      line2: 'DINAS PENDIDIKAN DAN KEBUDAYAAN',
      line3: 'SMA NEGERI 1 KUDUS',
      line4: 'Jl. Pramuka No. 41, Kudus',
      line5: '',
      line6: '',
      logoLeft: '',
      logoRight: '',
      logoLeftSize: 72,
      logoRightSize: 72,
      fontFamily: 'Times New Roman',
      lineSpacing: DEFAULT_KOP_LINE_SPACING,
      lineStyles: { ...DEFAULT_KOP_LINE_STYLES },
    },
    masterClasses: ['X-1', 'X-2', 'XI-1', 'XI-2', 'XII-1', 'XII-2'],
    masterSubjects: ['Matematika', 'Bahasa Indonesia', 'Bahasa Inggris', 'Sejarah'],
    masterExamTypes: ['Tugas', 'UH 1', 'UH 2', 'PTS', 'PAS'],
    masterAcademicYears: period.masterAcademicYears,
    specialClassMemberships: {},
    lessonPeriodSlots: DEFAULT_LESSON_PERIOD_SLOTS.map((slot) => ({ ...slot })),
    lessonBreakSlots: DEFAULT_LESSON_BREAK_SLOTS.map((brk) => ({ ...brk })),
  };
}

export function createEmptyDatabase(): PortalDatabase {
  const settings = createDefaultSettings();
  return {
    students: [],
    teachers: [],
    schedules: [],
    accounts: [],
    journals: [],
    grades: [],
    gradeMatrices: [],
    academicEvents: [],
    auditLogs: [],
    settings,
    session: {
      isLoggedIn: false,
      email: '',
      academicYear: settings.academicYear,
      semester: settings.semester,
    },
  };
}

export const COVER_ELEMENT_IDS: CoverElementId[] = [
  'header',
  'title',
  'period',
  'teacher',
  'assignments',
  'footer',
  'wave',
  'lines',
];

export const DEFAULT_COVER_LAYOUT: CoverLayoutSettings = {
  header: { x: 46, y: 0, scale: 1, widthPct: 52 },
  title: { x: 4, y: 15, scale: 1, widthPct: 86 },
  period: { x: 4, y: 36, scale: 1, widthPct: 78 },
  teacher: { x: 4, y: 47, scale: 1, widthPct: 80 },
  assignments: { x: 4, y: 58, scale: 1, widthPct: 82 },
  footer: { x: 24, y: 85, scale: 1, widthPct: 72 },
  wave: { x: 0, y: 78, scale: 1 },
  lines: { x: 75, y: 90, scale: 1 },
};

const clampCoverNum = (val: unknown, fallback: number, min: number, max: number): number => {
  const n = typeof val === 'number' ? val : Number(val);
  if (!Number.isFinite(n)) return fallback;
  return Math.round(Math.max(min, Math.min(max, n)) * 100) / 100;
};

export function normalizeCoverLayout(
  raw?: Partial<CoverLayoutSettings> | null
): CoverLayoutSettings {
  const out = {} as CoverLayoutSettings;
  COVER_ELEMENT_IDS.forEach((id) => {
    const def = DEFAULT_COVER_LAYOUT[id];
    const src = raw?.[id] as Partial<CoverBlockTransform> | undefined;
    const item: CoverBlockTransform = {
      x: clampCoverNum(src?.x, def.x, 0, 92),
      y: clampCoverNum(src?.y, def.y, 0, 94),
      scale: clampCoverNum(src?.scale, def.scale, 0.45, 2.4),
    };
    if (typeof def.widthPct === 'number') {
      item.widthPct = clampCoverNum(src?.widthPct, def.widthPct, 20, 96);
    }
    out[id] = item;
  });
  return out;
}

export function areCoverLayoutsEqual(
  a?: Partial<CoverLayoutSettings> | null,
  b?: Partial<CoverLayoutSettings> | null
): boolean {
  const na = normalizeCoverLayout(a);
  const nb = normalizeCoverLayout(b);
  return COVER_ELEMENT_IDS.every((id) => {
    const ba = na[id];
    const bb = nb[id];
    return (
      Math.abs(ba.x - bb.x) < 0.05 &&
      Math.abs(ba.y - bb.y) < 0.05 &&
      Math.abs(ba.scale - bb.scale) < 0.01 &&
      Math.abs((ba.widthPct ?? 0) - (bb.widthPct ?? 0)) < 0.05
    );
  });
}

export const DEFAULT_LESSON_PERIOD_SLOTS: LessonPeriodSlot[] = [
  { period: 1, startTime: '07:00', endTime: '07:45' },
  { period: 2, startTime: '07:45', endTime: '08:30' },
  { period: 3, startTime: '08:30', endTime: '09:15' },
  { period: 4, startTime: '09:15', endTime: '10:00' },
  { period: 5, startTime: '10:20', endTime: '11:05' },
  { period: 6, startTime: '11:05', endTime: '11:50' },
  { period: 7, startTime: '12:30', endTime: '13:15' },
  { period: 8, startTime: '13:15', endTime: '14:00' },
  { period: 9, startTime: '14:00', endTime: '14:45' },
  { period: 10, startTime: '14:45', endTime: '15:30' },
];

export const DEFAULT_LESSON_BREAK_SLOTS: LessonBreakSlot[] = [
  {
    id: 'brk-1',
    afterPeriod: 4,
    label: 'Istirahat 1',
    timeRange: '10:00 - 10:20',
  },
  {
    id: 'brk-2',
    afterPeriod: 6,
    label: 'Istirahat 2 / Ishoma',
    timeRange: '11:50 - 12:30',
    fridayTimeRange: '11:30 - 13:00',
  },
];

function sanitizeClockToken(raw: unknown): string {
  const s = typeof raw === 'string' ? raw.trim() : '';
  const m = s.match(/^(\d{1,2})[:.](\d{2})$/);
  if (!m) return '';
  const h = Number(m[1]);
  const min = Number(m[2]);
  if (!Number.isInteger(h) || !Number.isInteger(min) || h < 0 || h > 23 || min < 0 || min > 59) {
    return '';
  }
  return `${String(h).padStart(2, '0')}:${String(min).padStart(2, '0')}`;
}

export function normalizeLessonPeriodSlots(raw: unknown): LessonPeriodSlot[] {
  if (!Array.isArray(raw) || raw.length === 0) {
    return DEFAULT_LESSON_PERIOD_SLOTS.map((slot) => ({ ...slot }));
  }
  const byPeriod = new Map<number, LessonPeriodSlot>();
  raw.forEach((item) => {
    if (!item || typeof item !== 'object') return;
    const rec = item as Partial<LessonPeriodSlot>;
    const periodNum = Number(rec.period);
    if (!Number.isInteger(periodNum) || periodNum < 1 || periodNum > 16) return;
    const def = DEFAULT_LESSON_PERIOD_SLOTS.find((d) => d.period === periodNum);
    const startTime = sanitizeClockToken(rec.startTime) || def?.startTime || '07:00';
    const endTime = sanitizeClockToken(rec.endTime) || def?.endTime || '07:45';
    const fridayStartTime = sanitizeClockToken(rec.fridayStartTime);
    const fridayEndTime = sanitizeClockToken(rec.fridayEndTime);
    const clean: LessonPeriodSlot = {
      period: periodNum,
      startTime,
      endTime,
    };
    if (fridayStartTime && fridayEndTime) {
      clean.fridayStartTime = fridayStartTime;
      clean.fridayEndTime = fridayEndTime;
    }
    byPeriod.set(periodNum, clean);
  });
  if (byPeriod.size === 0) {
    return DEFAULT_LESSON_PERIOD_SLOTS.map((slot) => ({ ...slot }));
  }
  return Array.from(byPeriod.values())
    .sort((a, b) => a.period - b.period)
    .slice(0, 16);
}

export function normalizeLessonBreakSlots(raw: unknown): LessonBreakSlot[] {
  if (raw === undefined || raw === null) {
    return DEFAULT_LESSON_BREAK_SLOTS.map((brk) => ({ ...brk }));
  }
  if (!Array.isArray(raw)) {
    return DEFAULT_LESSON_BREAK_SLOTS.map((brk) => ({ ...brk }));
  }
  const seenIds = new Set<string>();
  const out: LessonBreakSlot[] = [];
  raw.slice(0, 12).forEach((item, idx) => {
    if (!item || typeof item !== 'object') return;
    const rec = item as Partial<LessonBreakSlot>;
    const afterPeriod = Number(rec.afterPeriod);
    if (!Number.isInteger(afterPeriod) || afterPeriod < 1 || afterPeriod > 15) return;
    const label = String(rec.label || `Istirahat ${idx + 1}`).trim().slice(0, 80) || `Istirahat ${idx + 1}`;
    const timeRange = String(rec.timeRange || '').trim().slice(0, 40);
    if (!timeRange) return;
    let id = String(rec.id || `brk-${idx + 1}`).trim().slice(0, 48) || `brk-${idx + 1}`;
    if (seenIds.has(id)) id = `${id}-${idx + 1}`;
    seenIds.add(id);
    const fridayTimeRange = String(rec.fridayTimeRange || '').trim().slice(0, 40);
    const clean: LessonBreakSlot = {
      id,
      afterPeriod,
      label,
      timeRange,
    };
    if (fridayTimeRange) {
      clean.fridayTimeRange = fridayTimeRange;
    }
    out.push(clean);
  });
  return out.sort((a, b) => a.afterPeriod - b.afterPeriod);
}

export function parseJamKeNumbers(jamKe: string): number[] {
  const cleaned = String(jamKe || '').trim();
  if (!cleaned || cleaned === '-') return [];
  const numbers = new Set<number>();
  const tokens = cleaned
    .split(/[,;&]+/)
    .map((t) => t.trim())
    .filter(Boolean);

  for (const token of tokens) {
    const rangeMatch = token.match(/^(\d+)\s*[-–—]\s*(\d+)$/);
    if (rangeMatch) {
      const start = parseInt(rangeMatch[1], 10);
      const end = parseInt(rangeMatch[2], 10);
      if (start >= 1 && end >= start && end - start <= 16) {
        for (let n = start; n <= end; n++) {
          if (n <= 16) numbers.add(n);
        }
        continue;
      }
    }
    const singleMatch = token.match(/(\d+)/);
    if (singleMatch) {
      const num = parseInt(singleMatch[1], 10);
      if (num >= 1 && num <= 16) numbers.add(num);
    }
  }
  return Array.from(numbers).sort((a, b) => a - b);
}

export function getPeriodTimeLabelMap(
  day: DayOfWeek | '',
  lessonPeriodSlots?: LessonPeriodSlot[]
): Record<number, string> {
  const slots = normalizeLessonPeriodSlots(lessonPeriodSlots);
  const isFriday = day === 'Jumat';
  const map: Record<number, string> = {};
  slots.forEach((slot) => {
    const start = isFriday && slot.fridayStartTime ? slot.fridayStartTime : slot.startTime;
    const end = isFriday && slot.fridayEndTime ? slot.fridayEndTime : slot.endTime;
    if (start && end) {
      map[slot.period] = `${start} - ${end}`;
    }
  });
  return map;
}

export function resolveSchoolTimeRange(
  jamKe: string,
  day: DayOfWeek | '',
  lessonPeriodSlots?: LessonPeriodSlot[]
): string {
  const nums = parseJamKeNumbers(jamKe);
  if (nums.length === 0) return '';
  const slots = normalizeLessonPeriodSlots(lessonPeriodSlots);
  const slotMap = new Map<number, LessonPeriodSlot>();
  slots.forEach((s) => slotMap.set(s.period, s));
  const isFriday = day === 'Jumat';

  const getBounds = (period: number): { start: string; end: string } | null => {
    const slot = slotMap.get(period);
    if (!slot) return null;
    const start = isFriday && slot.fridayStartTime ? slot.fridayStartTime : slot.startTime;
    const end = isFriday && slot.fridayEndTime ? slot.fridayEndTime : slot.endTime;
    return start && end ? { start, end } : null;
  };

  const segments: Array<{ start: number; end: number }> = [];
  let segStart = nums[0];
  let segEnd = nums[0];
  for (let i = 1; i < nums.length; i++) {
    if (nums[i] === segEnd + 1) {
      segEnd = nums[i];
    } else {
      segments.push({ start: segStart, end: segEnd });
      segStart = nums[i];
      segEnd = nums[i];
    }
  }
  segments.push({ start: segStart, end: segEnd });

  const ranges: string[] = [];
  segments.forEach((seg) => {
    const first = getBounds(seg.start);
    const last = getBounds(seg.end);
    if (first && last) {
      ranges.push(`${first.start} - ${last.end}`);
    } else if (first) {
      ranges.push(`${first.start} - ${first.end}`);
    } else if (last) {
      ranges.push(`${last.start} - ${last.end}`);
    }
  });
  return ranges.join(', ');
}

export interface ScheduleConflictItem {
  conflictType: 'both' | 'teacher' | 'class';
  existingSchedule: TeachingSchedule;
  overlappingPeriods: number[];
}

export function detectScheduleConflicts(params: {
  schedules: TeachingSchedule[];
  candidate: {
    id?: string | null;
    day: DayOfWeek | '';
    jamKe: string;
    className: string;
    teacherName: string;
    academicYear: string;
    semester: SemesterType;
  };
}): ScheduleConflictItem[] {
  const { schedules, candidate } = params;
  if (!candidate.day || !candidate.jamKe.trim()) return [];
  const candidatePeriods = new Set(parseJamKeNumbers(candidate.jamKe));
  if (candidatePeriods.size === 0) return [];

  const candTeacher = candidate.teacherName.trim().toLowerCase();
  const candClass = candidate.className.trim().toLowerCase();
  if (!candTeacher && !candClass) return [];

  const conflicts: ScheduleConflictItem[] = [];
  schedules.forEach((sch) => {
    if (candidate.id && sch.id === candidate.id) return;
    if (sch.academicYear !== candidate.academicYear || sch.semester !== candidate.semester) return;
    if (sch.day !== candidate.day) return;

    const existingTeacher = sch.teacherName.trim().toLowerCase();
    const existingClass = sch.className.trim().toLowerCase();
    const sameTeacher = Boolean(candTeacher && existingTeacher && candTeacher === existingTeacher);
    const sameClass = Boolean(candClass && existingClass && candClass === existingClass);
    if (!sameTeacher && !sameClass) return;

    const overlappingPeriods = parseJamKeNumbers(sch.jamKe).filter((p) => candidatePeriods.has(p));
    if (overlappingPeriods.length === 0) return;

    conflicts.push({
      conflictType: sameTeacher && sameClass ? 'both' : sameTeacher ? 'teacher' : 'class',
      existingSchedule: sch,
      overlappingPeriods,
    });
  });

  return conflicts;
}

export function getSignaturePresetCoords(
  preset: SignatureLayoutPreset | '',
  current?: Pick<SignaturePositionSettings, 'principalX' | 'principalY' | 'teacherX' | 'teacherY'>
): { principalX: number; principalY: number; teacherX: number; teacherY: number } {
  switch (preset) {
    case 'kanan-kiri':
      return { principalX: 62, principalY: 0, teacherX: 4, teacherY: 0 };
    case 'tengah':
      return { principalX: 20, principalY: 0, teacherX: 54, teacherY: 0 };
    case 'kiri':
      return { principalX: 4, principalY: 0, teacherX: 4, teacherY: 130 };
    case 'kanan':
      return { principalX: 62, principalY: 0, teacherX: 62, teacherY: 130 };
    case 'kiri-kanan':
      return { principalX: 4, principalY: 0, teacherX: 62, teacherY: 0 };
    case 'bebas':
    default:
      return {
        principalX: current?.principalX ?? 8,
        principalY: current?.principalY ?? 0,
        teacherX: current?.teacherX ?? 62,
        teacherY: current?.teacherY ?? 0,
      };
  }
}

export function sanitizeSignaturePositionSettings(
  sigPos: SignaturePositionSettings
): SignaturePositionSettings {
  const next: SignaturePositionSettings = { ...sigPos };
  const optionalKeys: (keyof SignaturePositionSettings)[] = [
    'principalSignatureWidth',
    'teacherSignatureWidth',
    'stampWidth',
    'principalBlockWidth',
    'teacherBlockWidth',
  ];
  for (const k of optionalKeys) {
    if (next[k] === undefined || next[k] === null || Number(next[k]) <= 0) {
      delete next[k];
    }
  }
  return next;
}

