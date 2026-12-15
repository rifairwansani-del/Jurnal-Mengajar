import { useCallback, useEffect, useRef, useState } from 'react';
import { onAuthStateChanged, signInWithPopup, signOut, type User } from 'firebase/auth';
import {
  collection,
  deleteDoc,
  doc,
  getDoc,
  getDocFromServer,
  getDocs,
  getDocsFromServer,
  limit,
  onSnapshot,
  orderBy,
  query,
  serverTimestamp,
  setDoc,
  updateDoc,
  where,
  writeBatch,
  type Unsubscribe,
} from 'firebase/firestore';
import {
  auth,
  db as firestoreDb,
  googleAuthProvider,
  handleFirestoreError,
  OperationType,
  testConnection,
} from '../lib/firebase';
import {
  AcademicCalendarCategory,
  AcademicCalendarEvent,
  AccountRole,
  AttendanceImportBatchResult,
  AttendanceImportSessionInput,
  AttendanceRecord,
  AuditLogAction,
  AuditLogEntity,
  AuditLogEntry,
  GradeEntry,
  GradeMatrixConfig,
  JournalEntry,
  MoveJournalsClassResult,
  PeriodMasterConfig,
  PeriodPullOptions,
  PeriodPullResult,
  PortalDatabase,
  ReportChartId,
  ReportPrintPreferences,
  ReportSectionId,
  SemesterType,
  SignaturePositionSettings,
  StaffScopeRecord,
  Student,
  SystemSettings,
  TableLayoutPreference,
  Teacher,
  TeacherAccountSyncInput,
  TeachingSchedule,
  UserAccount,
} from '../types';
import {
  areClassNamesEquivalent,
  assignClassToTeacherSubject,
  compareClassNames,
  compareStudentsByClassAndAbsent,
  createDefaultSettings,
  createEmptyDatabase,
  DEFAULT_ADMIN_EMAIL,
  DEFAULT_EXAM_TYPES,
  doesRecordBelongToPeriod,
  getAllTeacherClasses,
  getStudentsForClass,
  getStudentsForPeriod,
  getTeacherClassesForSubject,
  getTeachersForPeriod,
  getTeacherSubjects,
  isDailyGradeExamType,
  isNonTeachingSubjectLabel,
  isShiftedJournalEntry,
  makeGradeId,
  makeGradeMatrixId,
  makePeriodKey,
  makePeriodScopedId,
  normalizeDateToISO,
  normalizeEmailId,
  normalizeKopSurat,
  normalizeLessonBreakSlots,
  normalizeLessonPeriodSlots,
  normalizePhotoInputUrl,
  normalizeSpecialClassMemberships,
  normalizeTeacherSubjectClasses,
  promoteClassName,
  resolveBaselinePeriod,
  resolvePeriodMasterConfig,
  toFirestoreSafeId,
} from '../utils/portalHelpers';
import { getRoleCapabilities, isSessionAdmin, resolveUserRoleScope } from '../utils/rolePermissions';

const VALID_REPORT_SECTION_IDS: ReportSectionId[] = [
  'journal',
  'attendance',
  'attendance_monthly',
  'attendance_monitoring',
  'grades_daily',
  'grades',
  'grades_remedial',
  'grades_leger',
  'students_roster',
  'teacher_activity',
  'charts',
];

const VALID_REPORT_CHART_IDS: ReportChartId[] = [
  'bar_class',
  'line_trend',
  'doughnut_attendance',
  'hbar_subject',
  'pie_kkm',
];

function clampStr(value: unknown, maxLen: number): string {
  if (typeof value !== 'string') return '';
  return value.length > maxLen ? value.slice(0, maxLen) : value;
}

function isPlainObject(value: unknown): value is Record<string, unknown> {
  if (!value || typeof value !== 'object') return false;
  const proto = Object.getPrototypeOf(value);
  return proto === Object.prototype || proto === null;
}

function stripUndefined<T>(value: T): T {
  if (Array.isArray(value)) {
    return value.map((item) => stripUndefined(item)) as unknown as T;
  }
  if (isPlainObject(value)) {
    const out: Record<string, unknown> = {};
    Object.entries(value).forEach(([k, v]) => {
      if (v !== undefined) {
        out[k] = stripUndefined(v);
      }
    });
    return out as T;
  }
  return value;
}

function stripServerMeta<T extends Record<string, unknown>>(raw: T): Omit<T, 'serverCreatedAt' | 'serverUpdatedAt'> {
  const { serverCreatedAt: _c, serverUpdatedAt: _u, ...rest } = raw;
  return rest;
}

function normalizeReportPrefs(
  raw: Partial<ReportPrintPreferences> | undefined,
  fallback: ReportPrintPreferences
): ReportPrintPreferences {
  const merged = { ...fallback, ...(raw || {}) };
  let selectedReportTypes: ReportSectionId[];
  if (Array.isArray(raw?.selectedReportTypes)) {
    selectedReportTypes = raw.selectedReportTypes.filter((id): id is ReportSectionId =>
      VALID_REPORT_SECTION_IDS.includes(id as ReportSectionId)
    );
  } else if (raw?.reportType === 'package') {
    selectedReportTypes = ['journal', 'attendance', 'grades'];
  } else if (
    raw?.reportType &&
    VALID_REPORT_SECTION_IDS.includes(raw.reportType as ReportSectionId)
  ) {
    selectedReportTypes = [raw.reportType as ReportSectionId];
  } else {
    selectedReportTypes = fallback.selectedReportTypes;
  }

  const selectedChartTypes = Array.isArray(raw?.selectedChartTypes)
    ? raw.selectedChartTypes.filter((id): id is ReportChartId =>
        VALID_REPORT_CHART_IDS.includes(id as ReportChartId)
      )
    : fallback.selectedChartTypes || VALID_REPORT_CHART_IDS;

  const selectedSubjects = Array.isArray(raw?.selectedSubjects)
    ? raw.selectedSubjects.filter((s): s is string => typeof s === 'string' && s.trim().length > 0)
    : raw?.subjectFilter && raw.subjectFilter !== 'ALL'
    ? [raw.subjectFilter]
    : fallback.selectedSubjects || [];

  const rawSheetOrientations = isPlainObject(raw?.sheetOrientations)
    ? raw.sheetOrientations
    : fallback.sheetOrientations;
  const normalizedSheetOrientations: Record<string, 'portrait' | 'landscape'> = {};
  if (isPlainObject(rawSheetOrientations)) {
    Object.entries(rawSheetOrientations).forEach(([k, v]) => {
      if (k && (v === 'portrait' || v === 'landscape')) {
        normalizedSheetOrientations[clampStr(k, 160)] = v;
      }
    });
  }

  const rawTableLayouts = isPlainObject(raw?.tableLayouts)
    ? raw.tableLayouts
    : fallback.tableLayouts;
  const normalizedTableLayouts: Record<string, TableLayoutPreference> = {};
  if (isPlainObject(rawTableLayouts)) {
    Object.entries(rawTableLayouts)
      .slice(0, 30)
      .forEach(([k, v]) => {
        if (!k || !isPlainObject(v)) return;
        const entry: TableLayoutPreference = {};
        if (typeof v.widthPct === 'number' && Number.isFinite(v.widthPct)) {
          entry.widthPct = Math.max(50, Math.min(100, Math.round(v.widthPct)));
        }
        if (typeof v.fontSizePt === 'number' && Number.isFinite(v.fontSizePt)) {
          entry.fontSizePt = Math.max(5.5, Math.min(12, Math.round(v.fontSizePt * 10) / 10));
        }
        if (typeof v.cellPaddingPx === 'number' && Number.isFinite(v.cellPaddingPx)) {
          entry.cellPaddingPx = Math.max(1.5, Math.min(12, Math.round(v.cellPaddingPx * 10) / 10));
        }
        if (Array.isArray(v.colWidthsPx) && v.colWidthsPx.length > 0) {
          const cols = v.colWidthsPx
            .slice(0, 60)
            .map((w) => Number(w))
            .filter((w) => Number.isFinite(w) && w > 0)
            .map((w) => Math.max(18, Math.min(900, Math.round(w))));
          if (cols.length > 0) entry.colWidthsPx = cols;
        }
        if (
          entry.widthPct !== undefined ||
          entry.fontSizePt !== undefined ||
          entry.cellPaddingPx !== undefined ||
          entry.colWidthsPx !== undefined
        ) {
          normalizedTableLayouts[clampStr(k, 80)] = entry;
        }
      });
  }

  return {
    ...merged,
    selectedReportTypes,
    selectedChartTypes,
    selectedSubjects,
    selectedTeacherId:
      typeof raw?.selectedTeacherId === 'string'
        ? raw.selectedTeacherId
        : fallback.selectedTeacherId ?? '',
    showSignatureImage: raw?.showSignatureImage ?? fallback.showSignatureImage,
    sheetOrientations: normalizedSheetOrientations,
    tableLayouts: normalizedTableLayouts,
  };
}

function normalizeSignaturePosition(
  raw: Partial<SignaturePositionSettings> | undefined,
  fallback: SignaturePositionSettings
): SignaturePositionSettings {
  const legacySig = raw?.signatureSize;
  const clampOpt = (val: unknown, min: number, max: number): number | undefined => {
    const n = Number(val);
    return Number.isFinite(n) && n > 0 ? Math.max(min, Math.min(max, Math.round(n))) : undefined;
  };
  const out: SignaturePositionSettings = {
    ...fallback,
    ...(raw || {}),
    principalSignatureSize:
      raw?.principalSignatureSize ?? legacySig ?? fallback.principalSignatureSize,
    teacherSignatureSize:
      raw?.teacherSignatureSize ?? legacySig ?? fallback.teacherSignatureSize,
    stampSize: raw?.stampSize ?? fallback.stampSize,
    principalSigOffsetX: raw?.principalSigOffsetX ?? fallback.principalSigOffsetX,
    principalSigOffsetY: raw?.principalSigOffsetY ?? fallback.principalSigOffsetY,
    teacherSigOffsetX: raw?.teacherSigOffsetX ?? fallback.teacherSigOffsetX,
    teacherSigOffsetY: raw?.teacherSigOffsetY ?? fallback.teacherSigOffsetY,
    stampOffsetX: raw?.stampOffsetX ?? fallback.stampOffsetX,
    stampOffsetY: raw?.stampOffsetY ?? fallback.stampOffsetY,
    stampTarget: 'kepsek',
  };
  const pSigW = clampOpt(raw?.principalSignatureWidth, 20, 480);
  const tSigW = clampOpt(raw?.teacherSignatureWidth, 20, 480);
  const stW = clampOpt(raw?.stampWidth, 20, 360);
  const pBlkW = clampOpt(raw?.principalBlockWidth, 150, 420);
  const tBlkW = clampOpt(raw?.teacherBlockWidth, 150, 420);
  if (pSigW !== undefined) out.principalSignatureWidth = pSigW;
  else delete out.principalSignatureWidth;
  if (tSigW !== undefined) out.teacherSignatureWidth = tSigW;
  else delete out.teacherSignatureWidth;
  if (stW !== undefined) out.stampWidth = stW;
  else delete out.stampWidth;
  if (pBlkW !== undefined) out.principalBlockWidth = pBlkW;
  else delete out.principalBlockWidth;
  if (tBlkW !== undefined) out.teacherBlockWidth = tBlkW;
  else delete out.teacherBlockWidth;
  return out;
}

function normalizePeriodConfigs(
  raw: unknown
): Record<string, PeriodMasterConfig> | undefined {
  if (!isPlainObject(raw)) return undefined;
  const out: Record<string, PeriodMasterConfig> = {};
  Object.entries(raw)
    .slice(0, 60)
    .forEach(([key, val]) => {
      if (!key || !isPlainObject(val)) return;
      const yr = clampStr(val.academicYear, 32).trim();
      if (!yr) return;
      const sem: SemesterType = val.semester === 'Genap' ? 'Genap' : 'Ganjil';
      const normalizedKey = makePeriodKey(yr, sem);
      out[normalizedKey] = {
        academicYear: yr,
        semester: sem,
        masterClasses: Array.isArray(val.masterClasses)
          ? val.masterClasses.map((c) => clampStr(String(c || '').trim(), 64)).filter(Boolean).slice(0, 100)
          : [],
        masterSubjects: Array.isArray(val.masterSubjects)
          ? val.masterSubjects.map((s) => clampStr(String(s || '').trim(), 120)).filter(Boolean).slice(0, 100)
          : [],
        masterExamTypes: Array.isArray(val.masterExamTypes)
          ? val.masterExamTypes.map((e) => clampStr(String(e || '').trim(), 64)).filter(Boolean).slice(0, 50)
          : [...DEFAULT_EXAM_TYPES],
        specialClassMemberships: normalizeSpecialClassMemberships(
          val.specialClassMemberships as Record<string, string[]> | undefined
        ),
      };
    });
  return out;
}

function buildPeriodConfigSnapshot(
  academicYear: string,
  semester: SemesterType,
  settings: Pick<
    SystemSettings,
    'masterClasses' | 'masterSubjects' | 'masterExamTypes' | 'specialClassMemberships'
  >
): PeriodMasterConfig {
  return {
    academicYear,
    semester,
    masterClasses: [...settings.masterClasses].slice(0, 100),
    masterSubjects: [...settings.masterSubjects].slice(0, 100),
    masterExamTypes:
      settings.masterExamTypes.length > 0
        ? [...settings.masterExamTypes].slice(0, 50)
        : [...DEFAULT_EXAM_TYPES],
    specialClassMemberships: normalizeSpecialClassMemberships(settings.specialClassMemberships),
  };
}

function patchActivePeriodMasterFields(
  settings: SystemSettings,
  patch: Partial<
    Pick<
      SystemSettings,
      'masterClasses' | 'masterSubjects' | 'masterExamTypes' | 'specialClassMemberships'
    >
  >,
  targetYear?: string,
  targetSemester?: SemesterType
): SystemSettings {
  const year = (targetYear || settings.academicYear).trim();
  const sem: SemesterType = targetSemester || settings.semester;
  const activeCfg = resolvePeriodMasterConfig(settings, year, sem);
  const nextCfg: PeriodMasterConfig = {
    academicYear: year,
    semester: sem,
    masterClasses: patch.masterClasses ?? activeCfg.masterClasses,
    masterSubjects: patch.masterSubjects ?? activeCfg.masterSubjects,
    masterExamTypes: patch.masterExamTypes ?? activeCfg.masterExamTypes,
    specialClassMemberships: normalizeSpecialClassMemberships(
      patch.specialClassMemberships ?? activeCfg.specialClassMemberships
    ),
  };
  const nextPeriodConfigs = {
    ...(settings.periodConfigs || {}),
    [makePeriodKey(year, sem)]: nextCfg,
  };
  const isGlobalActive = year === settings.academicYear && sem === settings.semester;
  return {
    ...settings,
    ...(isGlobalActive
      ? {
          masterClasses: nextCfg.masterClasses,
          masterSubjects: nextCfg.masterSubjects,
          masterExamTypes: nextCfg.masterExamTypes,
          specialClassMemberships: nextCfg.specialClassMemberships,
        }
      : {}),
    periodConfigs: nextPeriodConfigs,
  };
}

function normalizeSettings(raw: Partial<SystemSettings> | undefined): SystemSettings {
  const fallback = createDefaultSettings();
  if (!raw) return fallback;
  const cleanRaw = { ...raw } as Partial<SystemSettings> & { password?: unknown };
  delete cleanRaw.password;

  const resolvedYear = clampStr(cleanRaw.academicYear, 32) || fallback.academicYear;
  const resolvedSemester: SemesterType =
    cleanRaw.semester === 'Genap' ? 'Genap' : cleanRaw.semester === 'Ganjil' ? 'Ganjil' : fallback.semester;
  const normalizedPeriodConfigs = normalizePeriodConfigs(cleanRaw.periodConfigs);
  const rawYears = Array.isArray(cleanRaw.masterAcademicYears)
    ? cleanRaw.masterAcademicYears.map((y) => clampStr(String(y || '').trim(), 32)).filter(Boolean)
    : fallback.masterAcademicYears;
  const yearSet = new Set(rawYears);
  if (resolvedYear) yearSet.add(resolvedYear);
  if (cleanRaw.baselineAcademicYear?.trim()) yearSet.add(cleanRaw.baselineAcademicYear.trim());
  Object.values(normalizedPeriodConfigs || {}).forEach((cfg) => {
    if (cfg.academicYear) yearSet.add(cfg.academicYear);
  });
  const resolvedYears = Array.from(yearSet).slice(0, 30);

  const baselineYear = clampStr(cleanRaw.baselineAcademicYear, 32).trim() || undefined;
  const baselineSem: SemesterType | undefined = baselineYear
    ? cleanRaw.baselineSemester === 'Genap'
      ? 'Genap'
      : 'Ganjil'
    : undefined;

  return {
    ...fallback,
    ...cleanRaw,
    academicYear: resolvedYear,
    semester: resolvedSemester,
    effectiveDayMode:
      cleanRaw.effectiveDayMode === '6-hari'
        ? '6-hari'
        : cleanRaw.effectiveDayMode === '5-hari'
        ? '5-hari'
        : fallback.effectiveDayMode || '5-hari',
    baselineAcademicYear: baselineYear,
    baselineSemester: baselineSem,
    signatureLocation: clampStr(cleanRaw.signatureLocation ?? fallback.signatureLocation, 120),
    principalTitle: clampStr(cleanRaw.principalTitle ?? fallback.principalTitle, 120),
    principalName: clampStr(cleanRaw.principalName ?? fallback.principalName, 160),
    principalNip: clampStr(cleanRaw.principalNip ?? fallback.principalNip, 64),
    principalSignatureImage: clampStr(cleanRaw.principalSignatureImage ?? fallback.principalSignatureImage, 350000),
    defaultSchoolStampImage: clampStr(cleanRaw.defaultSchoolStampImage ?? fallback.defaultSchoolStampImage, 350000),
    teacherName: clampStr(cleanRaw.teacherName ?? fallback.teacherName, 160),
    teacherNip: clampStr(cleanRaw.teacherNip ?? fallback.teacherNip, 64),
    schoolName: clampStr(cleanRaw.schoolName ?? fallback.schoolName, 160),
    email: clampStr(cleanRaw.email ?? fallback.email, 160),
    themeId: cleanRaw.themeId || fallback.themeId,
    identity: {
      ...fallback.identity,
      ...(cleanRaw.identity || {}),
    },
    signaturePosition: normalizeSignaturePosition(
      cleanRaw.signaturePosition,
      fallback.signaturePosition
    ),
    reportPrintPreferences: normalizeReportPrefs(
      cleanRaw.reportPrintPreferences,
      fallback.reportPrintPreferences
    ),
    kopSurat: normalizeKopSurat(cleanRaw.kopSurat, fallback.kopSurat),
    masterClasses: Array.isArray(cleanRaw.masterClasses)
      ? cleanRaw.masterClasses.slice(0, 100)
      : fallback.masterClasses,
    masterSubjects: Array.isArray(cleanRaw.masterSubjects)
      ? cleanRaw.masterSubjects.slice(0, 100)
      : fallback.masterSubjects,
    masterExamTypes: Array.isArray(cleanRaw.masterExamTypes)
      ? cleanRaw.masterExamTypes.slice(0, 50)
      : fallback.masterExamTypes,
    masterAcademicYears: resolvedYears,
    specialClassMemberships: normalizeSpecialClassMemberships(
      cleanRaw.specialClassMemberships ?? fallback.specialClassMemberships
    ),
    periodConfigs: normalizedPeriodConfigs,
    lessonPeriodSlots: normalizeLessonPeriodSlots(cleanRaw.lessonPeriodSlots),
    lessonBreakSlots: normalizeLessonBreakSlots(cleanRaw.lessonBreakSlots),
  };
}

function normalizeStudent(raw: Partial<Student>, fallbackIdx = 0): Student {
  const safeId = clampStr(toFirestoreSafeId(raw.id || `st-${Date.now()}-${fallbackIdx}`), 160);
  const rawYear = clampStr((raw.academicYear || '').trim(), 32);
  const rawSem: SemesterType | undefined = rawYear
    ? raw.semester === 'Genap'
      ? 'Genap'
      : 'Ganjil'
    : undefined;
  return {
    id: safeId || `st-${Date.now()}-${fallbackIdx}`,
    nis: clampStr(raw.nis, 64),
    nisn: clampStr(raw.nisn, 64),
    name: clampStr(raw.name, 160) || 'Tanpa Nama',
    className: clampStr(raw.className, 64) || 'Umum',
    absentNo: clampStr(raw.absentNo, 32),
    birthPlace: clampStr(raw.birthPlace, 120),
    birthDate: raw.birthDate
      ? clampStr(normalizeDateToISO(raw.birthDate, String(raw.birthDate)), 32)
      : '',
    email: clampStr(raw.email, 160),
    photo: clampStr(normalizePhotoInputUrl(typeof raw.photo === 'string' ? raw.photo : ''), 350000),
    address: clampStr(raw.address, 400),
    phone: clampStr(raw.phone, 40),
    gender: raw.gender === 'P' ? 'P' : 'L',
    status:
      raw.status === 'Pindah' || raw.status === 'Lulus' || raw.status === 'Nonaktif'
        ? raw.status
        : 'Aktif',
    homeroomTeacher: clampStr(raw.homeroomTeacher, 160),
    counselorTeacher: clampStr(raw.counselorTeacher, 160),
    entryYear: clampStr(raw.entryYear, 32),
    ...(rawYear ? { academicYear: rawYear, semester: rawSem } : {}),
  };
}

function mapAccountRoleToPosition(role: AccountRole): string {
  switch (role) {
    case 'Kepala Sekolah':
      return 'Kepala Sekolah';
    case 'Wali Kelas':
      return 'Wali Kelas';
    case 'Guru BK':
      return 'Guru BK';
    case 'Admin':
      return 'Admin / Operator Sekolah';
    case 'Guru Mapel':
    default:
      return 'Guru Mata Pelajaran';
  }
}

function mapPositionToAccountRole(position: string): AccountRole | null {
  const norm = position.trim().toLowerCase();
  if (!norm) return null;
  if (norm === 'kepala sekolah') return 'Kepala Sekolah';
  if (norm === 'wali kelas') return 'Wali Kelas';
  if (norm === 'guru bk' || norm === 'bimbingan konseling' || norm === 'konselor') {
    return 'Guru BK';
  }
  if (
    norm === 'admin' ||
    norm === 'admin / operator sekolah' ||
    norm === 'operator sekolah'
  ) {
    return 'Admin';
  }
  if (norm === 'guru mata pelajaran' || norm === 'guru mapel') {
    return 'Guru Mapel';
  }
  return null;
}

function isAutoSyncablePosition(position: string): boolean {
  const trimmed = position.trim();
  return !trimmed || mapPositionToAccountRole(trimmed) !== null;
}

const NON_MASTER_SUBJECTS = new Set([
  '',
  '-',
  'umum / non-mapel',
  'semua mata pelajaran',
  'mapel',
]);

function addMissingSubjectsToMaster(
  currentSubjects: string[],
  candidates: string[]
): string[] | null {
  const next = [...currentSubjects];
  const existingLower = new Set(next.map((s) => s.trim().toLowerCase()));
  let changed = false;

  candidates.forEach((raw) => {
    const trimmed = raw.trim();
    const lower = trimmed.toLowerCase();
    if (!trimmed || NON_MASTER_SUBJECTS.has(lower)) return;
    if (existingLower.has(lower)) return;
    if (next.length >= 100) return;
    next.push(trimmed);
    existingLower.add(lower);
    changed = true;
  });

  return changed ? next : null;
}

function addMissingClassesToMaster(
  currentClasses: string[],
  candidates: string[]
): string[] | null {
  const existingLower = new Set(currentClasses.map((c) => c.trim().toLowerCase()));
  const next = [...currentClasses];
  let changed = false;

  candidates.forEach((raw) => {
    const trimmed = raw.trim();
    const lower = trimmed.toLowerCase();
    if (!trimmed || trimmed === '-' || existingLower.has(lower)) return;
    if (next.length >= 100) return;
    next.push(trimmed);
    existingLower.add(lower);
    changed = true;
  });

  if (!changed) return null;
  return next.sort(compareClassNames);
}

function addMissingAcademicYearsToMaster(
  currentYears: string[],
  candidates: string[]
): string[] | null {
  const existing = new Set(currentYears.map((y) => y.trim()).filter(Boolean));
  let changed = false;
  candidates.forEach((raw) => {
    const clean = clampStr((raw || '').trim(), 32);
    if (!clean || existing.has(clean)) return;
    if (existing.size >= 30) return;
    existing.add(clean);
    changed = true;
  });
  if (!changed) return null;
  return Array.from(existing).sort((a, b) => a.localeCompare(b));
}

function addMissingValuesToMaster(
  currentValues: string[],
  candidates: string[],
  maxItems = 100
): string[] | null {
  const existingLower = new Set(currentValues.map((v) => v.trim().toLowerCase()).filter(Boolean));
  const next = [...currentValues];
  let changed = false;
  candidates.forEach((raw) => {
    const trimmed = String(raw || '').trim();
    const lower = trimmed.toLowerCase();
    if (!trimmed || existingLower.has(lower)) return;
    if (next.length >= maxItems) return;
    next.push(trimmed);
    existingLower.add(lower);
    changed = true;
  });
  return changed ? next : null;
}

function makeAccountTeacherId(email: string): string {
  const clean = normalizeEmailId(email).replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '');
  return toFirestoreSafeId(`tch-acc-${clean || Date.now()}`);
}

function findMatchingTeacherIndex(teachers: Teacher[], acc: UserAccount): number {
  const emailLower = normalizeEmailId(acc.email || acc.id);
  const expectedId = makeAccountTeacherId(emailLower);
  const nipLower = (acc.nip || '').trim().toLowerCase();
  const nameLower = (acc.name || '').trim().toLowerCase();

  let idx = teachers.findIndex((t) => t.id === expectedId);
  if (idx >= 0) return idx;
  if (emailLower) {
    idx = teachers.findIndex((t) => normalizeEmailId(t.email || '') === emailLower);
    if (idx >= 0) return idx;
  }
  if (nipLower) {
    idx = teachers.findIndex((t) => (t.nip || '').trim().toLowerCase() === nipLower);
    if (idx >= 0) return idx;
  }
  if (nameLower) {
    idx = teachers.findIndex((t) => (t.name || '').trim().toLowerCase() === nameLower);
    if (idx >= 0) return idx;
  }
  return -1;
}

function hasMatchingTeacherForAccount(teachers: Teacher[], acc: UserAccount): boolean {
  return findMatchingTeacherIndex(teachers, acc) >= 0;
}

function findMatchingAccountIndexForTeacher(
  accounts: UserAccount[],
  teacher: Teacher
): number {
  const emailLower = normalizeEmailId(teacher.email || '');
  const nipLower = (teacher.nip || '').trim().toLowerCase();
  const nameLower = (teacher.name || '').trim().toLowerCase();

  let idx = accounts.findIndex((a) => makeAccountTeacherId(a.email || a.id) === teacher.id);
  if (idx >= 0) return idx;
  if (emailLower) {
    idx = accounts.findIndex((a) => normalizeEmailId(a.email || a.id) === emailLower);
    if (idx >= 0) return idx;
  }
  if (nipLower) {
    idx = accounts.findIndex((a) => (a.nip || '').trim().toLowerCase() === nipLower);
    if (idx >= 0) return idx;
  }
  if (nameLower) {
    idx = accounts.findIndex((a) => (a.name || '').trim().toLowerCase() === nameLower);
    if (idx >= 0) return idx;
  }
  return -1;
}

function resolveDefaultSubjectForRole(role: AccountRole, fallbackSubject: string): string {
  if (role === 'Guru BK') return 'Bimbingan Konseling';
  if (role === 'Kepala Sekolah' || role === 'Admin') return 'Umum / Non-Mapel';
  return fallbackSubject || '-';
}

function buildTeacherFromAccount(
  acc: UserAccount,
  defaultSubject: string,
  period?: { academicYear: string; semester: SemesterType }
): Teacher {
  const emailLower = normalizeEmailId(acc.email || acc.id);
  const baseId = makeAccountTeacherId(emailLower);
  const scopedId = period
    ? makePeriodScopedId('tch', period.academicYear, period.semester, baseId)
    : baseId;
  return normalizeTeacher({
    id: scopedId,
    nip: acc.nip || '',
    name: acc.name || emailLower,
    position: mapAccountRoleToPosition(acc.role),
    subject: resolveDefaultSubjectForRole(acc.role, defaultSubject),
    email: emailLower,
    phone: '',
    gender: 'L',
    employmentStatus: 'PNS',
    status: acc.status === 'Nonaktif' ? 'Nonaktif' : 'Aktif',
    address: '',
    photo: '',
    ...(period ? { academicYear: period.academicYear, semester: period.semester } : {}),
  });
}

function mergeTeacherWithAccount(
  existing: Teacher,
  acc: UserAccount,
  defaultSubject: string
): { teacher: Teacher; changed: boolean } {
  const emailLower = normalizeEmailId(acc.email || acc.id);
  const expectedId = makeAccountTeacherId(emailLower);
  const isPrimaryLinked =
    existing.id === expectedId ||
    existing.id.endsWith(`__${expectedId}`) ||
    (Boolean(emailLower) && normalizeEmailId(existing.email || '') === emailLower);

  const nextEmail = !existing.email.trim() && emailLower ? emailLower : existing.email;
  const nextNip =
    acc.nip.trim() && (!existing.nip.trim() || isPrimaryLinked)
      ? acc.nip.trim()
      : existing.nip;
  const nextName =
    acc.name.trim() &&
    (!existing.name.trim() || existing.name === 'Tanpa Nama' || isPrimaryLinked)
      ? acc.name.trim()
      : existing.name;
  const mappedPos = mapAccountRoleToPosition(acc.role);
  const nextPosition = isAutoSyncablePosition(existing.position)
    ? mappedPos
    : existing.position;
  const nextSubject =
    !existing.subject.trim() || existing.subject === '-'
      ? resolveDefaultSubjectForRole(acc.role, defaultSubject)
      : existing.subject;
  const nextStatus: Teacher['status'] =
    acc.status === 'Nonaktif'
      ? 'Nonaktif'
      : existing.status === 'Nonaktif'
      ? 'Aktif'
      : existing.status;

  const nextSubjects =
    existing.subjects && existing.subjects.length > 0
      ? existing.subjects
      : getTeacherSubjects({ subject: nextSubject });

  const updated = normalizeTeacher({
    ...existing,
    email: nextEmail,
    nip: nextNip,
    name: nextName,
    position: nextPosition,
    subject: nextSubject,
    subjects: nextSubjects,
    subjectClasses: existing.subjectClasses,
    status: nextStatus,
  });

  const changed =
    updated.email !== existing.email ||
    updated.nip !== existing.nip ||
    updated.name !== existing.name ||
    updated.position !== existing.position ||
    updated.subject !== existing.subject ||
    updated.status !== existing.status;

  return { teacher: updated, changed };
}

function normalizeTeacher(raw: Partial<Teacher>, fallbackIdx = 0): Teacher {
  const safeId = clampStr(toFirestoreSafeId(raw.id || `tch-${Date.now()}-${fallbackIdx}`), 160);
  const extractedSubjects = getTeacherSubjects({
    subject: typeof raw.subject === 'string' ? raw.subject : '',
    subjects: Array.isArray(raw.subjects) ? raw.subjects : undefined,
    subjectClasses:
      raw.subjectClasses && typeof raw.subjectClasses === 'object' ? raw.subjectClasses : undefined,
  })
    .map((s) => clampStr(s, 120))
    .filter(Boolean)
    .slice(0, 30);

  const normalizedSubjectClasses = normalizeTeacherSubjectClasses(
    extractedSubjects,
    raw.subjectClasses && typeof raw.subjectClasses === 'object' ? raw.subjectClasses : undefined
  );

  const limitedSubjectClasses: Record<string, string[]> = {};
  Object.entries(normalizedSubjectClasses)
    .slice(0, 30)
    .forEach(([k, clsList]) => {
      limitedSubjectClasses[clampStr(k, 120)] = clsList.slice(0, 60).map((c) => clampStr(c, 64));
    });

  const subjectSummary =
    extractedSubjects.length > 0
      ? clampStr(extractedSubjects.join(', '), 500)
      : clampStr(raw.subject, 500);

  const rawYear = clampStr((raw.academicYear || '').trim(), 32);
  const rawSem: SemesterType | undefined = rawYear
    ? raw.semester === 'Genap'
      ? 'Genap'
      : 'Ganjil'
    : undefined;

  return {
    id: safeId || `tch-${Date.now()}-${fallbackIdx}`,
    nip: clampStr(raw.nip, 64),
    name: clampStr(raw.name, 160) || 'Tanpa Nama',
    position: clampStr(raw.position, 160),
    subject: subjectSummary,
    subjects: extractedSubjects,
    subjectClasses: limitedSubjectClasses,
    email: clampStr(raw.email, 160),
    phone: clampStr(raw.phone, 40),
    gender: raw.gender === 'P' ? 'P' : 'L',
    employmentStatus:
      raw.employmentStatus === 'PPPK' ||
      raw.employmentStatus === 'Tetap Yayasan' ||
      raw.employmentStatus === 'Honorer'
        ? raw.employmentStatus
        : 'PNS',
    status: raw.status === 'Cuti' || raw.status === 'Nonaktif' ? raw.status : 'Aktif',
    address: clampStr(raw.address, 400),
    photo: clampStr(normalizePhotoInputUrl(typeof raw.photo === 'string' ? raw.photo : ''), 350000),
    ...(rawYear ? { academicYear: rawYear, semester: rawSem } : {}),
  };
}

function normalizeSchedule(
  raw: Partial<TeachingSchedule>,
  fallbackIdx = 0,
  fallbackAcademicYear = ''
): TeachingSchedule {
  const safeId = clampStr(toFirestoreSafeId(raw.id || `sch-${Date.now()}-${fallbackIdx}`), 160);
  const validDays = ['Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu'];
  const cleanYear = clampStr((raw.academicYear || '').trim(), 32) || clampStr(fallbackAcademicYear.trim(), 32);
  return {
    id: safeId || `sch-${Date.now()}-${fallbackIdx}`,
    day: validDays.includes(raw.day || '') ? (raw.day as TeachingSchedule['day']) : 'Senin',
    jamKe: clampStr(raw.jamKe, 32),
    timeRange: clampStr(raw.timeRange, 64),
    className: clampStr(raw.className, 64) || 'Umum',
    subject: clampStr(raw.subject, 120) || 'Mapel',
    teacherName: clampStr(raw.teacherName, 160),
    room: clampStr(raw.room, 80),
    academicYear: cleanYear,
    semester: raw.semester === 'Genap' ? 'Genap' : 'Ganjil',
    notes: clampStr(raw.notes, 400),
  };
}

function normalizeJournal(
  raw: Partial<JournalEntry>,
  fallbackIdx = 0,
  fallbackAcademicYear = ''
): JournalEntry {
  const safeId = clampStr(toFirestoreSafeId(raw.id || `jrn-${Date.now()}-${fallbackIdx}`), 160);
  const cleanYear = clampStr((raw.academicYear || '').trim(), 32) || clampStr(fallbackAcademicYear.trim(), 32);
  const fallbackIso = new Date().toISOString().slice(0, 10);
  return {
    id: safeId || `jrn-${Date.now()}-${fallbackIdx}`,
    date: clampStr(normalizeDateToISO(raw.date, fallbackIso), 32) || fallbackIso,
    jamKe: clampStr(raw.jamKe, 32),
    className: clampStr(raw.className, 64) || 'Umum',
    subject: clampStr(raw.subject, 120),
    topic: clampStr(raw.topic, 300) || '-',
    activity: clampStr(raw.activity, 2000),
    academicYear: cleanYear,
    semester: raw.semester === 'Genap' ? 'Genap' : 'Ganjil',
    attendance: raw.attendance && typeof raw.attendance === 'object' ? raw.attendance : {},
    status: raw.status === 'Direncanakan' ? 'Direncanakan' : 'Terlaksana',
    createdAt: clampStr(raw.createdAt, 64) || new Date().toISOString(),
  };
}

function normalizeGrade(
  raw: Partial<GradeEntry>,
  fallbackIdx = 0,
  fallbackAcademicYear = ''
): GradeEntry {
  const safeId = clampStr(toFirestoreSafeId(raw.id || `grd-${Date.now()}-${fallbackIdx}`), 160);
  const validMarkers = ['neutral', 'green', 'yellow', 'red', 'blue'];
  const rawScore = typeof raw.score === 'number' && !Number.isNaN(raw.score)
    ? Math.min(100, Math.max(0, raw.score))
    : null;
  const cleanYear = clampStr((raw.academicYear || '').trim(), 32) || clampStr(fallbackAcademicYear.trim(), 32);
  return {
    id: safeId || `grd-${Date.now()}-${fallbackIdx}`,
    className: clampStr(raw.className, 64) || 'Umum',
    subject: clampStr(raw.subject, 120) || 'Mapel',
    examType: clampStr(raw.examType, 64) || 'Tugas',
    studentId: clampStr(raw.studentId, 160) || 'unknown',
    score: rawScore,
    note: clampStr(raw.note, 500),
    marker: validMarkers.includes(raw.marker || '') ? (raw.marker as GradeEntry['marker']) : 'neutral',
    academicYear: cleanYear,
    semester: raw.semester === 'Genap' ? 'Genap' : 'Ganjil',
    updatedAt: clampStr(raw.updatedAt, 64) || new Date().toISOString(),
  };
}

function normalizeGradeMatrix(
  raw: Partial<GradeMatrixConfig>,
  fallbackIdx = 0,
  fallbackAcademicYear = '',
  fallbackOwnerEmail = '',
  fallbackOwnerName = ''
): GradeMatrixConfig {
  const rawEmail = normalizeEmailId(raw.ownerEmail || fallbackOwnerEmail || '');
  const cleanOwnerEmail =
    (rawEmail && rawEmail.includes('@') && rawEmail.includes('.') ? clampStr(rawEmail, 160) : '') ||
    DEFAULT_ADMIN_EMAIL;
  const cleanOwnerName =
    clampStr((raw.ownerName || fallbackOwnerName || cleanOwnerEmail).trim(), 160) ||
    cleanOwnerEmail;
  const cleanYear =
    clampStr((raw.academicYear || '').trim(), 32) || clampStr(fallbackAcademicYear.trim(), 32);
  const cleanSem: SemesterType = raw.semester === 'Genap' ? 'Genap' : 'Ganjil';
  const cleanCls = clampStr((raw.className || '').trim(), 64) || 'Umum';
  const cleanSubj = clampStr((raw.subject || '').trim(), 120) || 'Mapel';

  const seenCols = new Set<string>();
  const cleanExamTypes: string[] = [];
  if (Array.isArray(raw.examTypes)) {
    raw.examTypes.forEach((col) => {
      const cleaned = clampStr(String(col || '').trim(), 64);
      const lower = cleaned.toLowerCase();
      if (cleaned && !seenCols.has(lower) && cleanExamTypes.length < 40) {
        seenCols.add(lower);
        cleanExamTypes.push(cleaned);
      }
    });
  }
  if (cleanExamTypes.length === 0) {
    cleanExamTypes.push(...DEFAULT_EXAM_TYPES);
  }

  const deterministicId = makeGradeMatrixId(
    cleanYear,
    cleanSem,
    cleanCls,
    cleanSubj,
    cleanOwnerEmail
  );
  const safeId = clampStr(
    toFirestoreSafeId(raw.id || deterministicId || `mtx-${Date.now()}-${fallbackIdx}`),
    160
  );

  return {
    id: safeId || deterministicId,
    className: cleanCls,
    subject: cleanSubj,
    ownerEmail: cleanOwnerEmail,
    ownerName: cleanOwnerName,
    examTypes: cleanExamTypes,
    academicYear: cleanYear,
    semester: cleanSem,
    updatedAt: clampStr(raw.updatedAt, 64) || new Date().toISOString(),
  };
}

function normalizeAccount(
  raw: Partial<UserAccount>,
  fallbackStamp: string
): UserAccount {
  const emailLower = clampStr(normalizeEmailId(raw.email || raw.id || ''), 160);
  const validRoles = ['Admin', 'Guru Mapel', 'Wali Kelas', 'Guru BK', 'Kepala Sekolah'];
  const resolvedRole: UserAccount['role'] = validRoles.includes(raw.role || '')
    ? (raw.role as UserAccount['role'])
    : 'Guru Mapel';
  const cleanUsername = clampStr(
    String(raw.username || '').trim().toLowerCase(),
    64
  );
  return {
    id: emailLower,
    name: clampStr(raw.name, 160) || emailLower,
    email: emailLower,
    username: cleanUsername,
    hasPassword: Boolean(raw.hasPassword),
    role: resolvedRole,
    nip: clampStr(raw.nip, 64),
    status: raw.status === 'Nonaktif' ? 'Nonaktif' : 'Aktif',
    lastLogin: clampStr(raw.lastLogin, 64) || '-',
    signatureImage: clampStr(raw.signatureImage, 350000),
    schoolStampImage:
      resolvedRole === 'Kepala Sekolah'
        ? clampStr(raw.schoolStampImage || fallbackStamp, 350000)
        : '',
  };
}

const VALID_CALENDAR_CATEGORIES: AcademicCalendarCategory[] = [
  'libur_nasional',
  'libur_sekolah',
  'ujian',
  'rapat',
  'kegiatan',
];

function normalizeAcademicEvent(
  raw: Partial<AcademicCalendarEvent>,
  fallbackIdx = 0,
  fallbackAcademicYear = '',
  fallbackSemester: SemesterType = 'Ganjil'
): AcademicCalendarEvent {
  const safeId = clampStr(toFirestoreSafeId(raw.id || `cal-${Date.now()}-${fallbackIdx}`), 160);
  const category: AcademicCalendarCategory = VALID_CALENDAR_CATEGORIES.includes(
    raw.category as AcademicCalendarCategory
  )
    ? (raw.category as AcademicCalendarCategory)
    : 'kegiatan';
  const fallbackIso = new Date().toISOString().slice(0, 10);
  const startDate = clampStr(normalizeDateToISO(raw.startDate, fallbackIso), 32) || fallbackIso;
  const rawEnd = clampStr(normalizeDateToISO(raw.endDate || startDate, startDate), 32) || startDate;
  const endDate = rawEnd < startDate ? startDate : rawEnd;
  const cleanYear = clampStr((raw.academicYear || '').trim(), 32) || clampStr(fallbackAcademicYear.trim(), 32);
  const semester: SemesterType =
    raw.semester === 'Genap' ? 'Genap' : raw.semester === 'Ganjil' ? 'Ganjil' : fallbackSemester;
  return {
    id: safeId || `cal-${Date.now()}-${fallbackIdx}`,
    title: clampStr(raw.title, 160) || 'Agenda Sekolah',
    startDate,
    endDate,
    category,
    isHoliday: typeof raw.isHoliday === 'boolean' ? raw.isHoliday : category === 'libur_nasional' || category === 'libur_sekolah',
    academicYear: cleanYear,
    semester,
    description: clampStr(raw.description, 400),
    updatedAt: clampStr(raw.updatedAt, 64) || new Date().toISOString(),
  };
}

const VALID_AUDIT_ACTIONS: AuditLogAction[] = [
  'create',
  'update',
  'delete',
  'import',
  'sync',
  'period_transfer',
  'restore',
  'reset',
];

const VALID_AUDIT_ENTITIES: AuditLogEntity[] = [
  'journal',
  'schedule',
  'grade',
  'student',
  'teacher',
  'account',
  'settings',
  'calendar',
  'period',
  'database',
];

function normalizeAuditLog(raw: Partial<AuditLogEntry>, fallbackIdx = 0): AuditLogEntry {
  const safeId = clampStr(toFirestoreSafeId(raw.id || `aud-${Date.now()}-${fallbackIdx}`), 160);
  const validRoles: AccountRole[] = ['Admin', 'Guru Mapel', 'Wali Kelas', 'Guru BK', 'Kepala Sekolah'];
  const actorRole: AccountRole = validRoles.includes(raw.actorRole as AccountRole)
    ? (raw.actorRole as AccountRole)
    : 'Guru Mapel';
  const action: AuditLogAction = VALID_AUDIT_ACTIONS.includes(raw.action as AuditLogAction)
    ? (raw.action as AuditLogAction)
    : 'update';
  const entityType: AuditLogEntity = VALID_AUDIT_ENTITIES.includes(raw.entityType as AuditLogEntity)
    ? (raw.entityType as AuditLogEntity)
    : 'database';
  return {
    id: safeId || `aud-${Date.now()}-${fallbackIdx}`,
    timestamp: clampStr(raw.timestamp, 64) || new Date().toISOString(),
    actorEmail: clampStr(normalizeEmailId(raw.actorEmail || 'system@local'), 160) || 'system@local',
    actorName: clampStr(raw.actorName, 160) || 'Pengguna',
    actorRole,
    action,
    entityType,
    entityId: clampStr(raw.entityId, 160) || '-',
    summary: clampStr(raw.summary, 400) || '-',
    academicYear: clampStr(raw.academicYear, 32),
    semester: raw.semester === 'Genap' ? 'Genap' : 'Ganjil',
  };
}

function buildAuditLogEntry(
  targetDb: PortalDatabase,
  params: {
    action: AuditLogAction;
    entityType: AuditLogEntity;
    entityId: string;
    summary: string;
    academicYear?: string;
    semester?: SemesterType;
  }
): AuditLogEntry {
  const fallbackEmail = targetDb.session.email || targetDb.session.accountId || 'system@local';
  const actorEmail = clampStr(normalizeEmailId(fallbackEmail), 160) || 'system@local';
  const actorName = clampStr(targetDb.session.userName || targetDb.settings.teacherName || actorEmail, 160);
  const actorRole: AccountRole =
    actorEmail === DEFAULT_ADMIN_EMAIL
      ? 'Admin'
      : targetDb.session.userRole || 'Guru Mapel';
  return {
    id: `aud-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
    timestamp: new Date().toISOString(),
    actorEmail,
    actorName,
    actorRole,
    action: params.action,
    entityType: params.entityType,
    entityId: clampStr(toFirestoreSafeId(params.entityId || '-'), 160) || '-',
    summary: clampStr(params.summary, 400) || '-',
    academicYear: clampStr(params.academicYear || targetDb.session.academicYear || targetDb.settings.academicYear, 32),
    semester: params.semester || targetDb.session.semester || targetDb.settings.semester || 'Ganjil',
  };
}

function appendAuditLogToDb(
  targetDb: PortalDatabase,
  entry: AuditLogEntry
): PortalDatabase {
  return {
    ...targetDb,
    auditLogs: [entry, ...(targetDb.auditLogs || [])].slice(0, 300),
  };
}

function buildStaffScopeRecords(sourceDb: PortalDatabase): StaffScopeRecord[] {
  const activeYear = (sourceDb.settings.academicYear || sourceDb.session.academicYear || '').trim();
  const activeSem: SemesterType = sourceDb.settings.semester === 'Genap' ? 'Genap' : 'Ganjil';
  const periodTeachers = getTeachersForPeriod(sourceDb.teachers, sourceDb.settings, activeYear, activeSem);
  const periodStudents = getStudentsForPeriod(sourceDb.students, sourceDb.settings, activeYear, activeSem);
  const nowIso = new Date().toISOString();
  const records: StaffScopeRecord[] = [];
  const seenEmails = new Set<string>();

  sourceDb.accounts.forEach((acc) => {
    const emailLower = normalizeEmailId(acc.email || acc.id);
    if (!emailLower || !emailLower.includes('@') || seenEmails.has(emailLower)) return;
    seenEmails.add(emailLower);

    let tIdx = findMatchingTeacherIndex(periodTeachers, acc);
    let matchedTeacher: Teacher | null = tIdx >= 0 ? periodTeachers[tIdx] : null;
    if (!matchedTeacher) {
      tIdx = findMatchingTeacherIndex(sourceDb.teachers, acc);
      matchedTeacher = tIdx >= 0 ? sourceDb.teachers[tIdx] : null;
    }

    const nameSet = new Set(
      [acc.name, matchedTeacher?.name]
        .map((n) => (n || '').trim().toLowerCase())
        .filter(Boolean)
    );

    const subjectSet = new Set<string>();
    const addSubj = (val: string) => {
      const clean = (val || '').trim().toLowerCase();
      if (!clean || isNonTeachingSubjectLabel(clean) || subjectSet.size >= 40) return;
      subjectSet.add(clampStr(clean, 120));
    };
    if (matchedTeacher) {
      getTeacherSubjects(matchedTeacher).forEach(addSubj);
    }

    const classSet = new Set<string>();
    const addCls = (val: string) => {
      const clean = (val || '').trim();
      if (!clean || classSet.size >= 80) return;
      classSet.add(clampStr(clean, 64));
    };
    if (matchedTeacher) {
      getAllTeacherClasses(matchedTeacher).forEach(addCls);
    }

    const pairSet = new Set<string>();
    const addPair = (subj: string, cls: string) => {
      const cleanSubj = clampStr((subj || '').trim().toLowerCase(), 120);
      const cleanCls = clampStr((cls || '').trim(), 64);
      if (!cleanSubj || isNonTeachingSubjectLabel(cleanSubj) || !cleanCls) return;
      if (pairSet.size >= 250) return;
      pairSet.add(clampStr(`${cleanSubj}::${cleanCls}`, 200));
    };

    if (matchedTeacher) {
      getTeacherSubjects(matchedTeacher).forEach((subj) => {
        addSubj(subj);
        const subjLower = (subj || '').trim().toLowerCase();
        if (!subjLower || isNonTeachingSubjectLabel(subjLower)) return;
        const explicitClasses = getTeacherClassesForSubject(matchedTeacher, subj);
        if (explicitClasses.length > 0) {
          explicitClasses.forEach((cls) => addPair(subjLower, cls));
        } else {
          const schedForSubj = sourceDb.schedules.filter(
            (sc) =>
              sc.academicYear === activeYear &&
              sc.semester === activeSem &&
              nameSet.has((sc.teacherName || '').trim().toLowerCase()) &&
              (sc.subject || '').trim().toLowerCase() === subjLower &&
              Boolean(sc.className.trim())
          );
          if (schedForSubj.length > 0) {
            schedForSubj.forEach((sc) => addPair(subjLower, sc.className));
          } else {
            addPair(subjLower, '*');
          }
        }
      });
    }

    sourceDb.schedules.forEach((sc) => {
      if (
        sc.academicYear === activeYear &&
        sc.semester === activeSem &&
        nameSet.has((sc.teacherName || '').trim().toLowerCase())
      ) {
        addSubj(sc.subject);
        addCls(sc.className);
        addPair(sc.subject, sc.className);
      }
    });

    const homeroomSet = new Set<string>();
    const counselingSet = new Set<string>();
    periodStudents.forEach((st) => {
      const cls = (st.className || '').trim();
      if (!cls) return;
      if (nameSet.has((st.homeroomTeacher || '').trim().toLowerCase()) && homeroomSet.size < 40) {
        homeroomSet.add(clampStr(cls, 64));
      }
      if (nameSet.has((st.counselorTeacher || '').trim().toLowerCase()) && counselingSet.size < 40) {
        counselingSet.add(clampStr(cls, 64));
      }
    });
    if (acc.role === 'Guru BK' && matchedTeacher) {
      getAllTeacherClasses(matchedTeacher).forEach((c) => {
        const clean = (c || '').trim();
        if (clean && counselingSet.size < 40) counselingSet.add(clampStr(clean, 64));
      });
    }

    records.push({
      email: emailLower,
      teacherName: clampStr((matchedTeacher?.name || acc.name || '').trim().toLowerCase(), 160),
      role: acc.role,
      allowedSubjects: Array.from(subjectSet).sort((a, b) => a.localeCompare(b)),
      allowedClasses: Array.from(classSet).sort(compareClassNames),
      allowedPairs: Array.from(pairSet).sort((a, b) => a.localeCompare(b)),
      homeroomClasses: Array.from(homeroomSet).sort(compareClassNames),
      counselingClasses: Array.from(counselingSet).sort(compareClassNames),
      updatedAt: nowIso,
    });
  });

  return records;
}

interface BatchWriteOp {
  type: 'set' | 'update' | 'delete';
  collectionName: string;
  docId: string;
  data?: Record<string, unknown>;
}

async function commitBatchChunked(ops: BatchWriteOp[]): Promise<void> {
  const CHUNK_SIZE = 400;
  for (let i = 0; i < ops.length; i += CHUNK_SIZE) {
    const chunk = ops.slice(i, i + CHUNK_SIZE);
    const batch = writeBatch(firestoreDb);
    chunk.forEach((op) => {
      const ref = doc(firestoreDb, op.collectionName, op.docId);
      if (op.type === 'delete') {
        batch.delete(ref);
      } else if (op.type === 'set' && op.data) {
        batch.set(ref, stripUndefined(op.data));
      } else if (op.type === 'update' && op.data) {
        batch.update(ref, stripUndefined(op.data));
      }
    });
    await batch.commit();
  }
}

async function upsertDocSafe(
  collectionName: string,
  docId: string,
  payload: Record<string, unknown>
): Promise<void> {
  const docRef = doc(firestoreDb, collectionName, docId);
  const snap = await getDoc(docRef);
  if (snap.exists()) {
    await updateDoc(docRef, {
      ...stripUndefined(payload),
      serverUpdatedAt: serverTimestamp(),
    });
  } else {
    await setDoc(docRef, {
      ...stripUndefined(payload),
      serverCreatedAt: serverTimestamp(),
      serverUpdatedAt: serverTimestamp(),
    });
  }
}

interface CredentialSyncRecord {
  accountId: string;
  username: string;
  email: string;
  name: string;
  role: UserAccount['role'];
  nip: string;
  status: 'Aktif' | 'Nonaktif';
  passwordHash: string;
  salt: string;
  updatedAt: string;
}

export function usePortalStore() {
  const [db, setDb] = useState<PortalDatabase>(createEmptyDatabase);
  const [authLoading, setAuthLoading] = useState(true);
  const [signingIn, setSigningIn] = useState(false);
  const [dataLoading, setDataLoading] = useState(false);
  const [accessDeniedMessage, setAccessDeniedMessage] = useState<string | null>(null);
  const [pendingUserEmail, setPendingUserEmail] = useState<string | null>(null);
  const [fatalError, setFatalError] = useState<Error | null>(null);
  const [serverHasCredentials, setServerHasCredentials] = useState(true);
  const [syncing, setSyncing] = useState(false);
  const [lastSyncedAt, setLastSyncedAt] = useState<string | null>(null);

  const dbRef = useRef<PortalDatabase>(db);
  dbRef.current = db;

  const sessionOverrideRef = useRef<{
    academicYear?: string;
    semester?: SemesterType;
    applyOverride?: boolean;
  }>({});
  const unsubsRef = useRef<Unsubscribe[]>([]);
  const authModeRef = useRef<'none' | 'google' | 'credentials'>('none');
  const localTokenRef = useRef<string | null>(null);
  const credentialsMetaRef = useRef<Record<string, { username: string; hasPassword: boolean }>>({});
  const serverCredentialsCountRef = useRef<number | null>(null);
  const syncingCredentialsRef = useRef(false);
  const syncingNowRef = useRef(false);
  const initialServerSyncedRef = useRef(false);
  const autoSyncedTeachersRef = useRef(false);
  const localPeriodLockRef = useRef(false);
  const activeSyncCountRef = useRef(0);
  const syncStartMsRef = useRef(0);
  const syncStopTimerRef = useRef<number | null>(null);

  const beginSyncIndicator = useCallback(() => {
    if (syncStopTimerRef.current !== null) {
      window.clearTimeout(syncStopTimerRef.current);
      syncStopTimerRef.current = null;
    }
    if (activeSyncCountRef.current === 0) {
      syncStartMsRef.current = Date.now();
    }
    activeSyncCountRef.current += 1;
    setSyncing(true);
  }, []);

  const endSyncIndicator = useCallback((markSynced = false) => {
    if (markSynced) {
      setLastSyncedAt(new Date().toISOString());
    }
    activeSyncCountRef.current = Math.max(0, activeSyncCountRef.current - 1);
    if (activeSyncCountRef.current === 0) {
      const elapsed = Date.now() - syncStartMsRef.current;
      const remaining = Math.max(0, 650 - elapsed);
      if (remaining === 0) {
        setSyncing(false);
      } else {
        syncStopTimerRef.current = window.setTimeout(() => {
          syncStopTimerRef.current = null;
          if (activeSyncCountRef.current === 0) {
            setSyncing(false);
          }
        }, remaining);
      }
    }
  }, []);

  const trackSyncWrite = useCallback(
    async <T,>(task: () => Promise<T>, markSynced = true): Promise<T> => {
      const isOffline = typeof navigator !== 'undefined' && navigator.onLine === false;
      if (isOffline) {
        try {
          const res = await task();
          setLastSyncedAt(new Date().toISOString());
          return res;
        } catch (err) {
          throw err;
        }
      }
      beginSyncIndicator();
      let succeeded = false;
      try {
        const res = await task();
        succeeded = true;
        return res;
      } finally {
        endSyncIndicator(markSynced && succeeded);
      }
    },
    [beginSyncIndicator, endSyncIndicator]
  );

  useEffect(() => {
    return () => {
      if (syncStopTimerRef.current !== null) {
        window.clearTimeout(syncStopTimerRef.current);
      }
    };
  }, []);

  const cleanupListeners = useCallback(() => {
    unsubsRef.current.forEach((unsub) => unsub());
    unsubsRef.current = [];
  }, []);

  const reportFirestoreError = useCallback((err: unknown, op: OperationType, path: string) => {
    try {
      handleFirestoreError(err, op, path);
    } catch (wrapped) {
      setFatalError(wrapped instanceof Error ? wrapped : new Error(String(wrapped)));
    }
  }, []);

  const getActiveBearerToken = useCallback(async (): Promise<string | null> => {
    if (authModeRef.current === 'credentials') {
      return localTokenRef.current;
    }
    if (auth.currentUser) {
      return auth.currentUser.getIdToken();
    }
    return null;
  }, []);

  const syncAdminCredentialsWithCloud = useCallback(async (firebaseUser: User | null): Promise<void> => {
    if (!firebaseUser || syncingCredentialsRef.current) return;
    syncingCredentialsRef.current = true;
    try {
      const idToken = await firebaseUser.getIdToken();
      const cloudCredSnap = await getDocs(collection(firestoreDb, 'credential_sync'));
      const cloudMap = new Map<string, CredentialSyncRecord>();
      cloudCredSnap.docs.forEach((d) => {
        const raw = stripServerMeta(d.data() as Record<string, unknown>) as unknown as CredentialSyncRecord;
        if (raw && raw.accountId && raw.passwordHash && raw.salt) {
          cloudMap.set(normalizeEmailId(raw.accountId), raw);
        }
      });

      const syncRes = await fetch('/api/accounts/credentials-sync', {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          Authorization: `Bearer ${idToken}`,
        },
        body: JSON.stringify({
          credentials: Array.from(cloudMap.values()),
        }),
      });

      if (syncRes.ok) {
        const syncJson = (await syncRes.json()) as {
          ok?: boolean;
          credentials?: CredentialSyncRecord[];
          credentialsCount?: number;
        };
        const mergedList = Array.isArray(syncJson.credentials) ? syncJson.credentials : [];
        const metaOut: Record<string, { username: string; hasPassword: boolean }> = {};
        const toPushToCloud: CredentialSyncRecord[] = [];

        mergedList.forEach((rec) => {
          const id = normalizeEmailId(rec.accountId || rec.email);
          if (!id) return;
          metaOut[id] = {
            username: rec.username || '',
            hasPassword: Boolean(rec.passwordHash && rec.salt),
          };
          const existingCloud = cloudMap.get(id);
          const localTime = Date.parse(rec.updatedAt || '') || 0;
          const cloudTime = existingCloud ? Date.parse(existingCloud.updatedAt || '') || 0 : -1;
          if (!existingCloud || localTime > cloudTime) {
            toPushToCloud.push(rec);
          }
        });

        credentialsMetaRef.current = {
          ...credentialsMetaRef.current,
          ...metaOut,
        };

        const count =
          typeof syncJson.credentialsCount === 'number'
            ? syncJson.credentialsCount
            : Object.values(metaOut).filter((m) => m.username && m.hasPassword).length;
        serverCredentialsCountRef.current = count;
        setServerHasCredentials(count > 0);

        if (toPushToCloud.length > 0) {
          const ops: BatchWriteOp[] = toPushToCloud.map((rec) => {
            const id = normalizeEmailId(rec.accountId || rec.email);
            const exists = cloudMap.has(id);
            return {
              type: exists ? 'update' : 'set',
              collectionName: 'credential_sync',
              docId: id,
              data: exists
                ? { ...rec, serverUpdatedAt: serverTimestamp() }
                : {
                    ...rec,
                    serverCreatedAt: serverTimestamp(),
                    serverUpdatedAt: serverTimestamp(),
                  },
            };
          });
          await commitBatchChunked(ops);
        }
      }
    } catch {
      // Non-fatal; fallback to metadata endpoint
    } finally {
      syncingCredentialsRef.current = false;
    }
  }, []);

  const pushSnapshotToServer = useCallback(
    async (snapshotDb: PortalDatabase, markFirestoreSynced = false): Promise<void> => {
      try {
        const caps = getRoleCapabilities(snapshotDb.session.userRole, snapshotDb.session.email);
        if (caps.isReadOnlyMonitor) return;
        const token = await getActiveBearerToken();
        if (!token) return;
        const res = await fetch('/api/portal/state', {
          method: 'PUT',
          headers: {
            'Content-Type': 'application/json',
            Authorization: `Bearer ${token}`,
          },
          body: JSON.stringify({
            markFirestoreSynced,
            database: {
              students: snapshotDb.students,
              teachers: snapshotDb.teachers,
              schedules: snapshotDb.schedules,
              accounts: snapshotDb.accounts,
              journals: snapshotDb.journals,
              grades: snapshotDb.grades,
              gradeMatrices: snapshotDb.gradeMatrices || [],
              academicEvents: snapshotDb.academicEvents || [],
              auditLogs: (snapshotDb.auditLogs || []).slice(0, 300),
              settings: snapshotDb.settings,
            },
          }),
        });
        if (res.ok) {
          if (markFirestoreSynced) {
            setLastSyncedAt(new Date().toISOString());
          }
          const json = (await res.json()) as { credentialsCount?: number };
          if (typeof json.credentialsCount === 'number') {
            serverCredentialsCountRef.current = json.credentialsCount;
            setServerHasCredentials(json.credentialsCount > 0);
            if (
              json.credentialsCount === 0 &&
              authModeRef.current === 'google' &&
              auth.currentUser &&
              caps.isAdmin
            ) {
              void syncAdminCredentialsWithCloud(auth.currentUser);
            }
          }
        }
      } catch {
        // Non-fatal network hiccup
      }
    },
    [getActiveBearerToken, syncAdminCredentialsWithCloud]
  );

  const syncStaffScopesToFirestore = useCallback(async (sourceDb: PortalDatabase): Promise<void> => {
    if (authModeRef.current !== 'google' || !auth.currentUser || !isSessionAdmin(sourceDb.session)) {
      return;
    }
    try {
      const desired = buildStaffScopeRecords(sourceDb);
      const desiredMap = new Map(desired.map((rec) => [rec.email, rec]));
      const existingSnap = await getDocs(collection(firestoreDb, 'staff_scopes'));
      const existingMap = new Map<string, StaffScopeRecord>();
      existingSnap.docs.forEach((d) => {
        existingMap.set(d.id, stripServerMeta(d.data() as Record<string, unknown>) as unknown as StaffScopeRecord);
      });

      const ops: BatchWriteOp[] = [];
      existingMap.forEach((_val, docId) => {
        if (!desiredMap.has(docId)) {
          ops.push({ type: 'delete', collectionName: 'staff_scopes', docId });
        }
      });

      desired.forEach((rec) => {
        const prev = existingMap.get(rec.email);
        if (!prev) {
          ops.push({
            type: 'set',
            collectionName: 'staff_scopes',
            docId: rec.email,
            data: {
              ...rec,
              serverCreatedAt: serverTimestamp(),
              serverUpdatedAt: serverTimestamp(),
            },
          });
        } else {
          const changed =
            prev.teacherName !== rec.teacherName ||
            prev.role !== rec.role ||
            JSON.stringify(prev.allowedSubjects || []) !== JSON.stringify(rec.allowedSubjects) ||
            JSON.stringify(prev.allowedClasses || []) !== JSON.stringify(rec.allowedClasses) ||
            JSON.stringify(prev.allowedPairs || []) !== JSON.stringify(rec.allowedPairs || []) ||
            JSON.stringify(prev.homeroomClasses || []) !== JSON.stringify(rec.homeroomClasses) ||
            JSON.stringify(prev.counselingClasses || []) !== JSON.stringify(rec.counselingClasses);
          if (changed) {
            ops.push({
              type: 'update',
              collectionName: 'staff_scopes',
              docId: rec.email,
              data: {
                ...rec,
                serverUpdatedAt: serverTimestamp(),
              },
            });
          }
        }
      });

      if (ops.length > 0) {
        await commitBatchChunked(ops);
      }
    } catch {
      // Non-fatal scope sync failure; rules fall back cleanly
    }
  }, []);

  const applyPublicIdentity = useCallback(async () => {
    try {
      const res = await fetch('/api/public/identity');
      if (!res.ok) return;
      const contentType = res.headers.get('content-type') || '';
      if (!contentType.includes('application/json')) return;
      const json = (await res.json()) as {
        ok?: boolean;
        hasSavedSettings?: boolean;
        hasCredentials?: boolean;
        academicYear?: string;
        semester?: SemesterType;
        masterAcademicYears?: string[];
        themeId?: SystemSettings['themeId'];
        identity?: SystemSettings['identity'] | null;
      };
      if (!json.ok) return;
      if (typeof json.hasCredentials === 'boolean') {
        setServerHasCredentials(json.hasCredentials);
        if (!json.hasCredentials) {
          serverCredentialsCountRef.current = 0;
        }
      }
      if (!json.hasSavedSettings) return;
      if (authModeRef.current !== 'none') return;
      setDb((prev) => {
        if (prev.session.isLoggedIn) return prev;
        const nextYears =
          Array.isArray(json.masterAcademicYears) && json.masterAcademicYears.length > 0
            ? json.masterAcademicYears
            : prev.settings.masterAcademicYears;
        const nextYear = json.academicYear || prev.settings.academicYear;
        const nextSem = json.semester === 'Genap' ? 'Genap' : json.semester === 'Ganjil' ? 'Ganjil' : prev.settings.semester;
        return {
          ...prev,
          settings: normalizeSettings({
            ...prev.settings,
            academicYear: nextYear,
            semester: nextSem,
            masterAcademicYears: nextYears.includes(nextYear)
              ? nextYears
              : [...nextYears, nextYear],
            ...(json.themeId ? { themeId: json.themeId } : {}),
            ...(json.identity ? { identity: { ...prev.settings.identity, ...json.identity } } : {}),
          }),
          session: {
            ...prev.session,
            academicYear: nextYear,
            semester: nextSem,
          },
        };
      });
    } catch {
      // Non-fatal if backend is still starting
    }
  }, []);

  useEffect(() => {
    void testConnection();
    void applyPublicIdentity();
  }, [applyPublicIdentity]);

  useEffect(() => {
    const unsubscribeAuth = onAuthStateChanged(auth, async (firebaseUser: User | null) => {
      if (authModeRef.current === 'credentials' && localTokenRef.current && !firebaseUser) {
        return;
      }

      cleanupListeners();

      if (!firebaseUser) {
        authModeRef.current = 'none';
        initialServerSyncedRef.current = false;
        setDb(createEmptyDatabase());
        void applyPublicIdentity();
        setAccessDeniedMessage(null);
        setPendingUserEmail(null);
        setDataLoading(false);
        setAuthLoading(false);
        return;
      }

      authModeRef.current = 'google';
      localTokenRef.current = null;
      initialServerSyncedRef.current = false;

      const rawEmail = firebaseUser.email || '';
      const emailLower = normalizeEmailId(rawEmail);

      if (!emailLower || !firebaseUser.emailVerified) {
        setPendingUserEmail(emailLower || null);
        setAccessDeniedMessage(
          'Akun Google Anda tidak memiliki alamat email yang terverifikasi.'
        );
        setDataLoading(false);
        setAuthLoading(false);
        return;
      }

      setDataLoading(true);
      try {
        // Verify Firebase ID token with Express backend
        try {
          const idToken = await firebaseUser.getIdToken();
          await fetch('/api/auth/verify', {
            method: 'POST',
            headers: {
              'Content-Type': 'application/json',
              Authorization: `Bearer ${idToken}`,
            },
            body: JSON.stringify({
              academicYear: sessionOverrideRef.current.academicYear || '',
              semester: sessionOverrideRef.current.semester || 'Ganjil',
            }),
          });
        } catch {
          // Non-fatal if preview backend restarts briefly; Firestore security rules remain enforced
        }

        const isOnlineNow = typeof navigator === 'undefined' || navigator.onLine !== false;
        const isBootstrapAdmin = emailLower === DEFAULT_ADMIN_EMAIL;
        const userDocRef = doc(firestoreDb, 'users', firebaseUser.uid);

        try {
          const userSnap = await getDoc(userDocRef);
          if (!userSnap.exists()) {
            const createUserPromise = setDoc(userDocRef, {
              uid: firebaseUser.uid,
              email: emailLower,
              displayName: firebaseUser.displayName || emailLower,
              role: isBootstrapAdmin ? 'Admin' : 'Pending',
              createdAt: serverTimestamp(),
              lastLoginAt: serverTimestamp(),
            });
            if (isOnlineNow) {
              await createUserPromise;
            } else {
              void createUserPromise.catch(() => {});
            }
          } else {
            const existingData = userSnap.data();
            const updateUserPromise = updateDoc(userDocRef, {
              uid: firebaseUser.uid,
              email: emailLower,
              displayName: firebaseUser.displayName || existingData.displayName || emailLower,
              role: isBootstrapAdmin ? 'Admin' : existingData.role || 'Pending',
              lastLoginAt: serverTimestamp(),
            });
            if (isOnlineNow) {
              await updateUserPromise;
            } else {
              void updateUserPromise.catch(() => {});
            }
          }
        } catch (err) {
          if (isOnlineNow) {
            reportFirestoreError(err, OperationType.WRITE, `users/${firebaseUser.uid}`);
            setDataLoading(false);
            setAuthLoading(false);
            return;
          }
        }

        const accountDocRef = doc(firestoreDb, 'accounts', emailLower);
        let accountRecord: UserAccount | null = null;

        const ALLOWED_ACCOUNT_KEYS = new Set([
          'id',
          'name',
          'email',
          'username',
          'hasPassword',
          'role',
          'nip',
          'status',
          'lastLogin',
          'signatureImage',
          'schoolStampImage',
          'serverCreatedAt',
          'serverUpdatedAt',
        ]);

        let existingRawAccountData: Record<string, unknown> | null = null;
        try {
          const accSnap = await getDoc(accountDocRef);
          if (accSnap.exists()) {
            existingRawAccountData = accSnap.data() as Record<string, unknown>;
            accountRecord = normalizeAccount(existingRawAccountData as Partial<UserAccount>, '');
          }
        } catch (err) {
          reportFirestoreError(err, OperationType.GET, `accounts/${emailLower}`);
          setDataLoading(false);
          setAuthLoading(false);
          return;
        }

        if (!isBootstrapAdmin && (!accountRecord || accountRecord.status !== 'Aktif')) {
          setPendingUserEmail(emailLower);
          setAccessDeniedMessage(
            accountRecord?.status === 'Nonaktif'
              ? 'Akun Anda saat ini berstatus Nonaktif. Hubungi Admin sekolah untuk mengaktifkan kembali.'
              : `Email Google Anda belum terdaftar pada daftar akun sekolah. Hubungi Admin (${DEFAULT_ADMIN_EMAIL}) untuk mendaftarkan email ini di menu Manajemen Akun.`
          );
          setDb((prev) => ({
            ...prev,
            session: { ...prev.session, isLoggedIn: false },
          }));
          setDataLoading(false);
          setAuthLoading(false);
          return;
        }

        setAccessDeniedMessage(null);
        setPendingUserEmail(null);

        const nowStr = new Date().toISOString().slice(0, 16).replace('T', ' ');
        const defaultSettings = createDefaultSettings();

        if (!accountRecord && isBootstrapAdmin) {
          const initialAdminAccount: UserAccount = {
            id: emailLower,
            name: firebaseUser.displayName || defaultSettings.teacherName,
            email: emailLower,
            username: '',
            hasPassword: false,
            role: 'Admin',
            nip: defaultSettings.teacherNip,
            status: 'Aktif',
            lastLogin: nowStr,
            signatureImage: '',
            schoolStampImage: '',
          };
          try {
            await setDoc(accountDocRef, {
              ...initialAdminAccount,
              serverCreatedAt: serverTimestamp(),
              serverUpdatedAt: serverTimestamp(),
            });
            accountRecord = initialAdminAccount;
          } catch (err) {
            reportFirestoreError(err, OperationType.CREATE, `accounts/${emailLower}`);
          }
        } else if (accountRecord) {
          try {
            const hasUnexpectedKeys =
              existingRawAccountData !== null &&
              Object.keys(existingRawAccountData).some((k) => !ALLOWED_ACCOUNT_KEYS.has(k));

            if (isBootstrapAdmin && hasUnexpectedKeys) {
              // Cleanly repair any legacy fields on the admin account document
              const repairedAccount: UserAccount = {
                ...accountRecord,
                id: emailLower,
                email: emailLower,
                role: 'Admin',
                status: 'Aktif',
                lastLogin: nowStr,
              };
              const payload: Record<string, unknown> = {
                ...repairedAccount,
                serverUpdatedAt: serverTimestamp(),
              };
              if (existingRawAccountData?.serverCreatedAt !== undefined) {
                payload.serverCreatedAt = existingRawAccountData.serverCreatedAt;
              }
              const repairPromise = setDoc(accountDocRef, payload);
              if (isOnlineNow) await repairPromise;
              else void repairPromise.catch(() => {});
            } else {
              const updateLoginPromise = updateDoc(accountDocRef, {
                lastLogin: nowStr,
                serverUpdatedAt: serverTimestamp(),
              });
              if (isOnlineNow) await updateLoginPromise;
              else void updateLoginPromise.catch(() => {});
            }
          } catch (err) {
            if (isOnlineNow) {
              reportFirestoreError(err, OperationType.UPDATE, `accounts/${emailLower}`);
            }
          }
        }

        const resolvedRole = isBootstrapAdmin
          ? 'Admin'
          : accountRecord?.role || 'Guru Mapel';
        const isAdminUser = isBootstrapAdmin || resolvedRole === 'Admin';

        // Sync Admin credentials bi-directionally between Cloud Firestore (/credential_sync) and this Express server
        if (isAdminUser && isOnlineNow) {
          await syncAdminCredentialsWithCloud(firebaseUser);
        }

        // Load credential metadata (username & hasPassword) from Express server
        try {
          const idToken = await firebaseUser.getIdToken();
          const metaRes = await fetch('/api/accounts/credentials-meta', {
            headers: { Authorization: `Bearer ${idToken}` },
          });
          if (metaRes.ok) {
            const metaJson = (await metaRes.json()) as {
              ok?: boolean;
              items?: Record<string, { username: string; hasPassword: boolean }>;
            };
            if (metaJson.ok && metaJson.items) {
              credentialsMetaRef.current = {
                ...credentialsMetaRef.current,
                ...metaJson.items,
              };
            }
          }
        } catch {
          // Non-fatal
        }

        const settingsDocRef = doc(firestoreDb, 'settings', 'global');
        let resolvedSettings: SystemSettings = defaultSettings;
        let sessionAcademicYearOverride: string | null = null;
        let sessionSemesterOverride: SemesterType | null = null;
        localPeriodLockRef.current = false;
        try {
          const settingsSnap = await getDoc(settingsDocRef);
          const wantsOverride = Boolean(sessionOverrideRef.current.applyOverride);
          if (!settingsSnap.exists()) {
            const initialSettings = normalizeSettings({
              ...defaultSettings,
              ...(wantsOverride && sessionOverrideRef.current.academicYear
                ? { academicYear: sessionOverrideRef.current.academicYear }
                : {}),
              ...(wantsOverride && sessionOverrideRef.current.semester
                ? { semester: sessionOverrideRef.current.semester }
                : {}),
            });
            resolvedSettings = initialSettings;
            if (isAdminUser) {
              await setDoc(settingsDocRef, {
                ...stripUndefined(initialSettings),
                serverCreatedAt: serverTimestamp(),
                serverUpdatedAt: serverTimestamp(),
              });
            } else if (wantsOverride) {
              localPeriodLockRef.current = true;
              sessionAcademicYearOverride = initialSettings.academicYear;
              sessionSemesterOverride = initialSettings.semester;
            }
          } else {
            const savedSettings = normalizeSettings(
              stripServerMeta(settingsSnap.data() as Record<string, unknown>) as Partial<SystemSettings>
            );
            resolvedSettings = savedSettings;
            if (
              wantsOverride &&
              (sessionOverrideRef.current.academicYear || sessionOverrideRef.current.semester)
            ) {
              const nextYear = clampStr(sessionOverrideRef.current.academicYear, 32) || savedSettings.academicYear;
              const nextSem = sessionOverrideRef.current.semester || savedSettings.semester;
              const nextMasterYears = savedSettings.masterAcademicYears.includes(nextYear)
                ? savedSettings.masterAcademicYears
                : [...savedSettings.masterAcademicYears, nextYear].slice(0, 30);
              if (
                nextYear !== savedSettings.academicYear ||
                nextSem !== savedSettings.semester ||
                nextMasterYears.length !== savedSettings.masterAcademicYears.length
              ) {
                resolvedSettings = {
                  ...savedSettings,
                  academicYear: isAdminUser ? nextYear : savedSettings.academicYear,
                  semester: isAdminUser ? nextSem : savedSettings.semester,
                  masterAcademicYears: nextMasterYears,
                };
                if (isAdminUser) {
                  await updateDoc(settingsDocRef, {
                    academicYear: nextYear,
                    semester: nextSem,
                    masterAcademicYears: nextMasterYears,
                    serverUpdatedAt: serverTimestamp(),
                  });
                } else {
                  localPeriodLockRef.current = true;
                  sessionAcademicYearOverride = nextYear;
                  sessionSemesterOverride = nextSem;
                }
              }
            }
          }
        } catch (err) {
          reportFirestoreError(err, OperationType.WRITE, 'settings/global');
        }

        const resolvedName =
          accountRecord?.name || firebaseUser.displayName || resolvedSettings.teacherName || defaultSettings.teacherName;
        const ownMeta = credentialsMetaRef.current[emailLower];

        setDb((prev) => ({
          ...prev,
          settings: resolvedSettings,
          session: {
            isLoggedIn: true,
            authMethod: 'google',
            accountId: emailLower,
            username: ownMeta?.username || accountRecord?.username || '',
            email: emailLower,
            userName: resolvedName,
            userRole: resolvedRole,
            academicYear: sessionAcademicYearOverride || resolvedSettings.academicYear,
            semester: sessionSemesterOverride || resolvedSettings.semester,
          },
        }));

        const makeInitialGate = () => {
          let resolved = false;
          let resolver: () => void = () => {};
          const promise = new Promise<void>((resolve) => {
            resolver = resolve;
          });
          return {
            promise,
            mark: () => {
              if (!resolved) {
                resolved = true;
                resolver();
              }
            },
          };
        };

        const gSettings = makeInitialGate();
        const gAccounts = makeInitialGate();
        const gStudents = makeInitialGate();
        const gTeachers = makeInitialGate();
        const gSchedules = makeInitialGate();
        const gJournals = makeInitialGate();
        const gGrades = makeInitialGate();
        const gGradeMatrices = makeInitialGate();
        const gCalendar = makeInitialGate();
        const gAuditLogs = makeInitialGate();

        const unsubSettings = onSnapshot(
          settingsDocRef,
          (snapshot) => {
            if (snapshot.exists()) {
              const normalized = normalizeSettings(
                stripServerMeta(snapshot.data() as Record<string, unknown>) as Partial<SystemSettings>
              );
              setDb((prev) => {
                const keepLocalPeriod = localPeriodLockRef.current && !isSessionAdmin(prev.session);
                const mergedMasterYears =
                  keepLocalPeriod && prev.session.academicYear && !normalized.masterAcademicYears.includes(prev.session.academicYear)
                    ? [...normalized.masterAcademicYears, prev.session.academicYear]
                    : normalized.masterAcademicYears;
                return {
                  ...prev,
                  settings: { ...normalized, masterAcademicYears: mergedMasterYears },
                  session: {
                    ...prev.session,
                    academicYear: keepLocalPeriod ? prev.session.academicYear : normalized.academicYear,
                    semester: keepLocalPeriod ? prev.session.semester : normalized.semester,
                  },
                };
              });
            }
            gSettings.mark();
          },
          (error) => {
            gSettings.mark();
            reportFirestoreError(error, OperationType.GET, 'settings/global');
          }
        );

        const unsubAccounts = onSnapshot(
          collection(firestoreDb, 'accounts'),
          (snapshot) => {
            const list = snapshot.docs.map((d) => {
              const acc = normalizeAccount(
                stripServerMeta(d.data() as Record<string, unknown>) as Partial<UserAccount>,
                dbRef.current.settings.defaultSchoolStampImage
              );
              const meta = credentialsMetaRef.current[acc.id];
              return meta
                ? {
                    ...acc,
                    username: meta.username || acc.username || '',
                    hasPassword: meta.hasPassword || Boolean(acc.hasPassword),
                  }
                : acc;
            });
            const currentAcc = list.find(
              (a) => normalizeEmailId(a.email) === emailLower
            );
            setDb((prev) => ({
              ...prev,
              accounts: list,
              session: currentAcc
                ? {
                    ...prev.session,
                    accountId: currentAcc.id,
                    username: currentAcc.username || prev.session.username || '',
                    userName: currentAcc.name,
                    userRole: isBootstrapAdmin ? 'Admin' : currentAcc.role,
                  }
                : prev.session,
            }));
            gAccounts.mark();
          },
          (error) => {
            gAccounts.mark();
            reportFirestoreError(error, OperationType.LIST, 'accounts');
          }
        );

        const unsubStudents = onSnapshot(
          collection(firestoreDb, 'students'),
          (snapshot) => {
            const list = snapshot.docs.map((d, idx) =>
              normalizeStudent(
                stripServerMeta(d.data() as Record<string, unknown>) as Partial<Student>,
                idx
              )
            );
            setDb((prev) => ({ ...prev, students: list }));
            gStudents.mark();
          },
          (error) => {
            gStudents.mark();
            reportFirestoreError(error, OperationType.LIST, 'students');
          }
        );

        const unsubTeachers = onSnapshot(
          collection(firestoreDb, 'teachers'),
          (snapshot) => {
            const list = snapshot.docs.map((d, idx) =>
              normalizeTeacher(
                stripServerMeta(d.data() as Record<string, unknown>) as Partial<Teacher>,
                idx
              )
            );
            setDb((prev) => ({ ...prev, teachers: list }));
            gTeachers.mark();
          },
          (error) => {
            gTeachers.mark();
            reportFirestoreError(error, OperationType.LIST, 'teachers');
          }
        );

        const unsubSchedules = onSnapshot(
          collection(firestoreDb, 'schedules'),
          (snapshot) => {
            const fallbackYr =
              dbRef.current.settings.academicYear || createDefaultSettings().academicYear;
            const list = snapshot.docs.map((d, idx) =>
              normalizeSchedule(
                stripServerMeta(d.data() as Record<string, unknown>) as Partial<TeachingSchedule>,
                idx,
                fallbackYr
              )
            );
            setDb((prev) => ({ ...prev, schedules: list }));
            gSchedules.mark();
          },
          (error) => {
            gSchedules.mark();
            reportFirestoreError(error, OperationType.LIST, 'schedules');
          }
        );

        const unsubJournals = onSnapshot(
          collection(firestoreDb, 'journals'),
          (snapshot) => {
            const fallbackYr =
              dbRef.current.settings.academicYear || createDefaultSettings().academicYear;
            const list = snapshot.docs
              .map((d, idx) =>
                normalizeJournal(
                  stripServerMeta(d.data() as Record<string, unknown>) as Partial<JournalEntry>,
                  idx,
                  fallbackYr
                )
              )
              .sort((a, b) => b.createdAt.localeCompare(a.createdAt));
            setDb((prev) => ({ ...prev, journals: list }));
            gJournals.mark();
          },
          (error) => {
            gJournals.mark();
            reportFirestoreError(error, OperationType.LIST, 'journals');
          }
        );

        const unsubGrades = onSnapshot(
          collection(firestoreDb, 'grades'),
          (snapshot) => {
            const fallbackYr =
              dbRef.current.settings.academicYear || createDefaultSettings().academicYear;
            const list = snapshot.docs.map((d, idx) =>
              normalizeGrade(
                stripServerMeta(d.data() as Record<string, unknown>) as Partial<GradeEntry>,
                idx,
                fallbackYr
              )
            );
            setDb((prev) => ({ ...prev, grades: list }));
            gGrades.mark();
          },
          (error) => {
            gGrades.mark();
            reportFirestoreError(error, OperationType.LIST, 'grades');
          }
        );

        const unsubCalendar = onSnapshot(
          collection(firestoreDb, 'academic_events'),
          (snapshot) => {
            const fallbackYr =
              dbRef.current.settings.academicYear || createDefaultSettings().academicYear;
            const fallbackSem = dbRef.current.settings.semester || 'Ganjil';
            const list = snapshot.docs
              .map((d, idx) =>
                normalizeAcademicEvent(
                  stripServerMeta(d.data() as Record<string, unknown>) as Partial<AcademicCalendarEvent>,
                  idx,
                  fallbackYr,
                  fallbackSem
                )
              )
              .sort((a, b) => a.startDate.localeCompare(b.startDate));
            setDb((prev) => ({ ...prev, academicEvents: list }));
            gCalendar.mark();
          },
          (error) => {
            gCalendar.mark();
            reportFirestoreError(error, OperationType.LIST, 'academic_events');
          }
        );

        const unsubGradeMatrices = onSnapshot(
          collection(firestoreDb, 'grade_matrices'),
          (snapshot) => {
            const fallbackYr =
              dbRef.current.settings.academicYear || createDefaultSettings().academicYear;
            const list = snapshot.docs.map((d, idx) =>
              normalizeGradeMatrix(
                stripServerMeta(d.data() as Record<string, unknown>) as Partial<GradeMatrixConfig>,
                idx,
                fallbackYr
              )
            );
            setDb((prev) => ({ ...prev, gradeMatrices: list }));
            gGradeMatrices.mark();
          },
          () => {
            gGradeMatrices.mark();
          }
        );

        const canReadAllAuditLogs = isAdminUser || resolvedRole === 'Kepala Sekolah';
        const auditQuery = canReadAllAuditLogs
          ? query(collection(firestoreDb, 'audit_logs'), orderBy('timestamp', 'desc'), limit(250))
          : query(
              collection(firestoreDb, 'audit_logs'),
              where('actorEmail', '==', emailLower),
              limit(200)
            );
        const unsubAuditLogs = onSnapshot(
          auditQuery,
          (snapshot) => {
            const list = snapshot.docs
              .map((d, idx) =>
                normalizeAuditLog(
                  stripServerMeta(d.data() as Record<string, unknown>) as Partial<AuditLogEntry>,
                  idx
                )
              )
              .sort((a, b) => b.timestamp.localeCompare(a.timestamp))
              .slice(0, 300);
            setDb((prev) => ({ ...prev, auditLogs: list }));
            gAuditLogs.mark();
          },
          () => {
            gAuditLogs.mark();
          }
        );

        unsubsRef.current = [
          unsubSettings,
          unsubAccounts,
          unsubStudents,
          unsubTeachers,
          unsubSchedules,
          unsubJournals,
          unsubGrades,
          unsubGradeMatrices,
          unsubCalendar,
          unsubAuditLogs,
        ];

        await Promise.race([
          Promise.all([
            gSettings.promise,
            gAccounts.promise,
            gStudents.promise,
            gTeachers.promise,
            gSchedules.promise,
            gJournals.promise,
            gGrades.promise,
            gGradeMatrices.promise,
            gCalendar.promise,
            gAuditLogs.promise,
          ]),
          new Promise<void>((resolve) => window.setTimeout(resolve, 6000)),
        ]);

        if (isAdminUser) {
          window.setTimeout(() => {
            void syncStaffScopesToFirestore(dbRef.current);
          }, 800);
        }
      } finally {
        setDataLoading(false);
        setAuthLoading(false);
      }
    });

    return () => {
      unsubscribeAuth();
      cleanupListeners();
    };
  }, [applyPublicIdentity, cleanupListeners, reportFirestoreError, syncAdminCredentialsWithCloud]);

  const promoteLocalServerEditsToFirestore = useCallback(async (): Promise<boolean> => {
    const cur = dbRef.current;
    if (!cur.session.isLoggedIn || authModeRef.current !== 'google') return false;
    const sessionCaps = getRoleCapabilities(cur.session.userRole, cur.session.email);
    const sessionAdmin = sessionCaps.isAdmin;
    if (sessionCaps.isReadOnlyMonitor) return false;

    try {
      const token = await getActiveBearerToken();
      if (!token) return false;
      const stateRes = await fetch('/api/portal/state', {
        headers: { Authorization: `Bearer ${token}` },
      });
      if (!stateRes.ok) return false;
      const contentType = stateRes.headers.get('content-type') || '';
      if (!contentType.includes('application/json')) return false;

      const stateJson = (await stateRes.json()) as {
        ok?: boolean;
        database?: {
          students?: Student[];
          teachers?: Teacher[];
          schedules?: TeachingSchedule[];
          journals?: JournalEntry[];
          grades?: GradeEntry[];
          gradeMatrices?: GradeMatrixConfig[];
          academicEvents?: AcademicCalendarEvent[];
          auditLogs?: AuditLogEntry[];
          settings?: SystemSettings;
        } | null;
        meta?: { lastLocalEditAt?: number; lastFirestoreSyncAt?: number };
      };
      const lastLocal = Number(stateJson.meta?.lastLocalEditAt) || 0;
      const lastCloud = Number(stateJson.meta?.lastFirestoreSyncAt) || 0;
      if (!(lastLocal > lastCloud && stateJson.database)) return false;

      const localDb = stateJson.database;
      const ops: BatchWriteOp[] = [];
      const fallbackYr = cur.settings.academicYear || createDefaultSettings().academicYear;
      const fallbackSem: SemesterType = cur.settings.semester === 'Genap' ? 'Genap' : 'Ganjil';

      const roleScope = resolveUserRoleScope(cur);

      if (sessionCaps.canEditStudents) {
        const studentMap = new Map(cur.students.map((s) => [s.id, s]));
        (localDb.students || []).forEach((raw, idx) => {
          const clean = normalizeStudent(raw, idx);
          const existing = studentMap.get(clean.id);
          if (!existing) {
            if (!sessionAdmin) return;
            ops.push({
              type: 'set',
              collectionName: 'students',
              docId: clean.id,
              data: { ...clean, serverCreatedAt: serverTimestamp(), serverUpdatedAt: serverTimestamp() },
            });
          } else {
            if (!sessionAdmin && !roleScope.canEditStudentRecord(existing)) return;
            const mergedStudent = sessionAdmin
              ? clean
              : {
                  ...clean,
                  nis: existing.nis,
                  nisn: existing.nisn,
                  className: existing.className,
                  homeroomTeacher: existing.homeroomTeacher,
                  counselorTeacher: existing.counselorTeacher,
                  academicYear: existing.academicYear,
                  semester: existing.semester,
                };
            if (JSON.stringify(mergedStudent) !== JSON.stringify(existing)) {
              ops.push({
                type: 'update',
                collectionName: 'students',
                docId: clean.id,
                data: { ...mergedStudent, serverUpdatedAt: serverTimestamp() },
              });
            }
          }
        });
      }

      if (sessionAdmin) {
        const teacherMap = new Map(cur.teachers.map((t) => [t.id, t]));
        (localDb.teachers || []).forEach((raw, idx) => {
          const clean = normalizeTeacher(raw, idx);
          const existing = teacherMap.get(clean.id);
          if (!existing) {
            ops.push({
              type: 'set',
              collectionName: 'teachers',
              docId: clean.id,
              data: { ...clean, serverCreatedAt: serverTimestamp(), serverUpdatedAt: serverTimestamp() },
            });
          } else if (JSON.stringify(clean) !== JSON.stringify(existing)) {
            ops.push({
              type: 'update',
              collectionName: 'teachers',
              docId: clean.id,
              data: { ...clean, serverUpdatedAt: serverTimestamp() },
            });
          }
        });
      }

      const localSchedules = (localDb.schedules || []).map((raw, idx) =>
        normalizeSchedule(raw, idx, fallbackYr)
      );
      if (sessionCaps.canManageSchedules) {
        const schMap = new Map(cur.schedules.map((s) => [s.id, s]));
        localSchedules.forEach((clean) => {
          const existing = schMap.get(clean.id);
          const effectiveClean =
            !sessionAdmin && !clean.teacherName.trim()
              ? {
                  ...clean,
                  teacherName: roleScope.matchedTeacher?.name || cur.session.userName || '',
                }
              : clean;
          if (!sessionAdmin) {
            if (!roleScope.isOwnSchedule(effectiveClean)) return;
            if (existing && !roleScope.isOwnSchedule(existing)) return;
          }
          if (!existing) {
            ops.push({
              type: 'set',
              collectionName: 'schedules',
              docId: effectiveClean.id,
              data: { ...effectiveClean, serverCreatedAt: serverTimestamp(), serverUpdatedAt: serverTimestamp() },
            });
          } else if (JSON.stringify(effectiveClean) !== JSON.stringify(existing)) {
            ops.push({
              type: 'update',
              collectionName: 'schedules',
              docId: effectiveClean.id,
              data: { ...effectiveClean, serverUpdatedAt: serverTimestamp() },
            });
          }
        });
      }

      const localJournals = (localDb.journals || []).map((raw, idx) =>
        normalizeJournal(raw, idx, fallbackYr)
      );
      if (sessionCaps.canWriteJournals) {
        const jrnMap = new Map(cur.journals.map((j) => [j.id, j]));
        localJournals.forEach((clean) => {
          const existing = jrnMap.get(clean.id);
          if (!sessionAdmin) {
            if (!roleScope.canWriteJournalFor(clean.className, clean.subject)) return;
            if (existing && !roleScope.canWriteJournalFor(existing.className, existing.subject)) return;
          }
          if (!existing) {
            ops.push({
              type: 'set',
              collectionName: 'journals',
              docId: clean.id,
              data: { ...clean, serverCreatedAt: serverTimestamp(), serverUpdatedAt: serverTimestamp() },
            });
          } else {
            const mergedJournal = { ...clean, createdAt: existing.createdAt };
            if (JSON.stringify(mergedJournal) !== JSON.stringify(existing)) {
              ops.push({
                type: 'update',
                collectionName: 'journals',
                docId: clean.id,
                data: { ...mergedJournal, serverUpdatedAt: serverTimestamp() },
              });
            }
          }
        });
      }

      const localGrades = (localDb.grades || []).map((raw, idx) =>
        normalizeGrade(raw, idx, fallbackYr)
      );
      if (sessionCaps.canWriteGrades) {
        const grdMap = new Map(cur.grades.map((g) => [g.id, g]));
        localGrades.forEach((clean) => {
          const existing = grdMap.get(clean.id);
          if (!sessionAdmin) {
            if (!roleScope.canWriteGradeFor(clean.className, clean.subject)) return;
            if (existing && !roleScope.canWriteGradeFor(existing.className, existing.subject)) return;
          }
          if (!existing || clean.updatedAt > existing.updatedAt) {
            ops.push({
              type: existing ? 'update' : 'set',
              collectionName: 'grades',
              docId: clean.id,
              data: existing
                ? { ...clean, serverUpdatedAt: serverTimestamp() }
                : { ...clean, serverCreatedAt: serverTimestamp(), serverUpdatedAt: serverTimestamp() },
            });
          }
        });
      }

      const localGradeMatrices = (localDb.gradeMatrices || []).map((raw, idx) =>
        normalizeGradeMatrix(raw, idx, fallbackYr, cur.session.email, cur.session.userName)
      );
      if (sessionCaps.canWriteGrades) {
        const mtxMap = new Map((cur.gradeMatrices || []).map((m) => [m.id, m]));
        const sessionEmailLower = normalizeEmailId(cur.session.email);
        localGradeMatrices.forEach((clean) => {
          const existing = mtxMap.get(clean.id);
          if (!sessionAdmin) {
            if (!roleScope.canWriteGradeFor(clean.className, clean.subject)) return;
            if (clean.ownerEmail !== sessionEmailLower) return;
            if (
              existing &&
              (existing.ownerEmail !== sessionEmailLower ||
                !roleScope.canWriteGradeFor(existing.className, existing.subject))
            ) {
              return;
            }
          }
          if (!existing || clean.updatedAt > existing.updatedAt) {
            ops.push({
              type: existing ? 'update' : 'set',
              collectionName: 'grade_matrices',
              docId: clean.id,
              data: existing
                ? { ...clean, serverUpdatedAt: serverTimestamp() }
                : { ...clean, serverCreatedAt: serverTimestamp(), serverUpdatedAt: serverTimestamp() },
            });
          }
        });
      }

      if (sessionAdmin) {
        const localSet = localDb.settings ? normalizeSettings(localDb.settings) : null;
        const yearCandidates = [
          ...(localSet?.masterAcademicYears || []),
          localSet?.academicYear || '',
          ...localSchedules.map((s) => s.academicYear),
          ...localJournals.map((j) => j.academicYear),
          ...localGrades.map((g) => g.academicYear),
          ...localGradeMatrices.map((m) => m.academicYear),
          ...cur.schedules.map((s) => s.academicYear),
          ...cur.journals.map((j) => j.academicYear),
          ...cur.grades.map((g) => g.academicYear),
          ...(cur.gradeMatrices || []).map((m) => m.academicYear),
        ];
        const mergedYears = addMissingAcademicYearsToMaster(
          cur.settings.masterAcademicYears,
          yearCandidates
        );
        const mergedClasses = addMissingValuesToMaster(
          cur.settings.masterClasses,
          localSet?.masterClasses || [],
          100
        );
        const mergedSubjects = addMissingValuesToMaster(
          cur.settings.masterSubjects,
          localSet?.masterSubjects || [],
          100
        );
        const mergedExamTypes = addMissingValuesToMaster(
          cur.settings.masterExamTypes,
          localSet?.masterExamTypes || [],
          50
        );

        const mergedSpecialMemberships: Record<string, string[]> = {
          ...(cur.settings.specialClassMemberships || {}),
        };
        if (localSet?.specialClassMemberships) {
          Object.entries(localSet.specialClassMemberships).forEach(([cls, ids]) => {
            if (!mergedSpecialMemberships[cls] || mergedSpecialMemberships[cls].length === 0) {
              mergedSpecialMemberships[cls] = ids;
            } else {
              mergedSpecialMemberships[cls] = Array.from(
                new Set([...mergedSpecialMemberships[cls], ...ids])
              ).slice(0, 150);
            }
          });
        }

        const nextSettingsCandidate = normalizeSettings({
          ...cur.settings,
          ...(localSet || {}),
          masterAcademicYears: mergedYears || cur.settings.masterAcademicYears,
          masterClasses: mergedClasses || cur.settings.masterClasses,
          masterSubjects: mergedSubjects || cur.settings.masterSubjects,
          masterExamTypes: mergedExamTypes || cur.settings.masterExamTypes,
          specialClassMemberships: normalizeSpecialClassMemberships(mergedSpecialMemberships),
        });

        if (JSON.stringify(nextSettingsCandidate) !== JSON.stringify(cur.settings)) {
          const settingsSnap = await getDoc(doc(firestoreDb, 'settings', 'global'));
          ops.push({
            type: settingsSnap.exists() ? 'update' : 'set',
            collectionName: 'settings',
            docId: 'global',
            data: settingsSnap.exists()
              ? { ...nextSettingsCandidate, serverUpdatedAt: serverTimestamp() }
              : {
                  ...nextSettingsCandidate,
                  serverCreatedAt: serverTimestamp(),
                  serverUpdatedAt: serverTimestamp(),
                },
          });
        }
      }

      if (sessionAdmin && Array.isArray(localDb.academicEvents)) {
        const calMap = new Map(cur.academicEvents.map((ev) => [ev.id, ev]));
        localDb.academicEvents.forEach((raw, idx) => {
          const clean = normalizeAcademicEvent(raw, idx, fallbackYr, fallbackSem);
          const existing = calMap.get(clean.id);
          if (!existing || clean.updatedAt > existing.updatedAt) {
            ops.push({
              type: existing ? 'update' : 'set',
              collectionName: 'academic_events',
              docId: clean.id,
              data: existing
                ? { ...clean, serverUpdatedAt: serverTimestamp() }
                : { ...clean, serverCreatedAt: serverTimestamp(), serverUpdatedAt: serverTimestamp() },
            });
          }
        });
      }

      if (Array.isArray(localDb.auditLogs)) {
        const existingLogIds = new Set(cur.auditLogs.map((l) => l.id));
        const currentEmailLower = normalizeEmailId(cur.session.email);
        localDb.auditLogs.forEach((raw, idx) => {
          const clean = normalizeAuditLog(raw, idx);
          if (existingLogIds.has(clean.id)) return;
          if (!sessionAdmin && clean.actorEmail !== currentEmailLower) return;
          ops.push({
            type: 'set',
            collectionName: 'audit_logs',
            docId: clean.id,
            data: { ...clean, serverCreatedAt: serverTimestamp(), serverUpdatedAt: serverTimestamp() },
          });
        });
      }

      if (ops.length > 0) {
        await commitBatchChunked(ops);
        return true;
      }
    } catch {
      // Non-fatal
    }
    return false;
  }, [getActiveBearerToken]);

  // Sync live Firestore snapshot to Express server; promote un-synced local credential edits into Firestore first
  useEffect(() => {
    if (!db.session.isLoggedIn || db.session.authMethod !== 'google' || dataLoading) {
      return;
    }
    const sessionCaps = getRoleCapabilities(db.session.userRole, db.session.email);
    if (sessionCaps.isReadOnlyMonitor) {
      return;
    }
    const timer = window.setTimeout(() => {
      void (async () => {
        if (!initialServerSyncedRef.current) {
          initialServerSyncedRef.current = true;
          const promoted = await promoteLocalServerEditsToFirestore();
          if (promoted) return;
        }
        await pushSnapshotToServer(dbRef.current, true);
      })();
    }, 550);
    return () => window.clearTimeout(timer);
  }, [
    db.session.isLoggedIn,
    db.session.authMethod,
    db.session.userRole,
    db.session.email,
    db.students,
    db.teachers,
    db.schedules,
    db.accounts,
    db.journals,
    db.grades,
    db.gradeMatrices,
    db.academicEvents,
    db.auditLogs,
    db.settings,
    dataLoading,
    promoteLocalServerEditsToFirestore,
    pushSnapshotToServer,
  ]);

  const syncDatabaseNow = useCallback(async (): Promise<{
    ok: boolean;
    mode: 'cloud' | 'server-only';
    message: string;
  }> => {
    if (syncingNowRef.current) {
      return {
        ok: true,
        mode: authModeRef.current === 'google' ? 'cloud' : 'server-only',
        message: 'Sinkronisasi sedang berjalan...',
      };
    }

    const cur = dbRef.current;
    if (!cur.session.isLoggedIn) {
      return {
        ok: false,
        mode: 'server-only',
        message: 'Silakan masuk terlebih dahulu untuk menyinkronkan data.',
      };
    }

    if (typeof navigator !== 'undefined' && navigator.onLine === false) {
      return {
        ok: false,
        mode: authModeRef.current === 'google' ? 'cloud' : 'server-only',
        message:
          'Perangkat sedang offline. Perubahan disimpan aman di cache perangkat dan otomatis tersinkron saat internet terhubung kembali.',
      };
    }

    syncingNowRef.current = true;
    beginSyncIndicator();
    let syncSucceeded = false;
    try {
      if (authModeRef.current === 'google' && auth.currentUser) {
        const firebaseUser = auth.currentUser;
        await promoteLocalServerEditsToFirestore();

        const caps = getRoleCapabilities(cur.session.userRole, cur.session.email);
        if (caps.isAdmin) {
          await syncAdminCredentialsWithCloud(firebaseUser);
        }

        try {
          const idToken = await firebaseUser.getIdToken();
          const metaRes = await fetch('/api/accounts/credentials-meta', {
            headers: { Authorization: `Bearer ${idToken}` },
          });
          if (metaRes.ok) {
            const contentType = metaRes.headers.get('content-type') || '';
            if (contentType.includes('application/json')) {
              const metaJson = (await metaRes.json()) as {
                ok?: boolean;
                items?: Record<string, { username: string; hasPassword: boolean }>;
              };
              if (metaJson.ok && metaJson.items) {
                credentialsMetaRef.current = {
                  ...credentialsMetaRef.current,
                  ...metaJson.items,
                };
              }
            }
          }
        } catch {
          // Non-fatal on static hosting
        }

        const emailLower = normalizeEmailId(cur.session.email);
        const canReadAllAuditLogs = caps.isAdmin || cur.session.userRole === 'Kepala Sekolah';
        const auditQuery = canReadAllAuditLogs
          ? query(collection(firestoreDb, 'audit_logs'), orderBy('timestamp', 'desc'), limit(250))
          : query(
              collection(firestoreDb, 'audit_logs'),
              where('actorEmail', '==', emailLower),
              limit(200)
            );

        const [
          settingsSnap,
          accountsSnap,
          studentsSnap,
          teachersSnap,
          schedulesSnap,
          journalsSnap,
          gradesSnap,
          gradeMatricesSnap,
          calendarSnap,
          auditSnap,
        ] = await Promise.all([
          getDocFromServer(doc(firestoreDb, 'settings', 'global')),
          getDocsFromServer(collection(firestoreDb, 'accounts')),
          getDocsFromServer(collection(firestoreDb, 'students')),
          getDocsFromServer(collection(firestoreDb, 'teachers')),
          getDocsFromServer(collection(firestoreDb, 'schedules')),
          getDocsFromServer(collection(firestoreDb, 'journals')),
          getDocsFromServer(collection(firestoreDb, 'grades')),
          getDocsFromServer(collection(firestoreDb, 'grade_matrices')).catch(() => null),
          getDocsFromServer(collection(firestoreDb, 'academic_events')).catch(() => null),
          getDocsFromServer(auditQuery).catch(() => null),
        ]);

        const latestCur = dbRef.current;
        const nextSettings = settingsSnap.exists()
          ? normalizeSettings(
              stripServerMeta(settingsSnap.data() as Record<string, unknown>) as Partial<SystemSettings>
            )
          : latestCur.settings;

        const keepLocalPeriod = localPeriodLockRef.current && !isSessionAdmin(latestCur.session);
        const mergedMasterYears =
          keepLocalPeriod &&
          latestCur.session.academicYear &&
          !nextSettings.masterAcademicYears.includes(latestCur.session.academicYear)
            ? [...nextSettings.masterAcademicYears, latestCur.session.academicYear]
            : nextSettings.masterAcademicYears;

        const finalSettings: SystemSettings = {
          ...nextSettings,
          masterAcademicYears: mergedMasterYears,
        };

        const nextAccounts = accountsSnap.docs.map((d) => {
          const acc = normalizeAccount(
            stripServerMeta(d.data() as Record<string, unknown>) as Partial<UserAccount>,
            finalSettings.defaultSchoolStampImage
          );
          const meta = credentialsMetaRef.current[acc.id];
          return meta
            ? {
                ...acc,
                username: meta.username || acc.username || '',
                hasPassword: meta.hasPassword || Boolean(acc.hasPassword),
              }
            : acc;
        });

        const nextStudents = studentsSnap.docs.map((d, idx) =>
          normalizeStudent(
            stripServerMeta(d.data() as Record<string, unknown>) as Partial<Student>,
            idx
          )
        );
        const nextTeachers = teachersSnap.docs.map((d, idx) =>
          normalizeTeacher(
            stripServerMeta(d.data() as Record<string, unknown>) as Partial<Teacher>,
            idx
          )
        );
        const fallbackYear = finalSettings.academicYear || createDefaultSettings().academicYear;
        const fallbackSem: SemesterType = finalSettings.semester === 'Genap' ? 'Genap' : 'Ganjil';
        const nextSchedules = schedulesSnap.docs.map((d, idx) =>
          normalizeSchedule(
            stripServerMeta(d.data() as Record<string, unknown>) as Partial<TeachingSchedule>,
            idx,
            fallbackYear
          )
        );
        const nextJournals = journalsSnap.docs.map((d, idx) =>
          normalizeJournal(
            stripServerMeta(d.data() as Record<string, unknown>) as Partial<JournalEntry>,
            idx,
            fallbackYear
          )
        );
        const nextGrades = gradesSnap.docs.map((d, idx) =>
          normalizeGrade(
            stripServerMeta(d.data() as Record<string, unknown>) as Partial<GradeEntry>,
            idx,
            fallbackYear
          )
        );
        const nextGradeMatrices = gradeMatricesSnap
          ? gradeMatricesSnap.docs.map((d, idx) =>
              normalizeGradeMatrix(
                stripServerMeta(d.data() as Record<string, unknown>) as Partial<GradeMatrixConfig>,
                idx,
                fallbackYear
              )
            )
          : latestCur.gradeMatrices || [];
        const nextCalendar = calendarSnap
          ? calendarSnap.docs
              .map((d, idx) =>
                normalizeAcademicEvent(
                  stripServerMeta(d.data() as Record<string, unknown>) as Partial<AcademicCalendarEvent>,
                  idx,
                  fallbackYear,
                  fallbackSem
                )
              )
              .sort((a, b) => a.startDate.localeCompare(b.startDate))
          : latestCur.academicEvents;
        const nextAuditLogs = auditSnap
          ? auditSnap.docs
              .map((d, idx) =>
                normalizeAuditLog(
                  stripServerMeta(d.data() as Record<string, unknown>) as Partial<AuditLogEntry>,
                  idx
                )
              )
              .sort((a, b) => b.timestamp.localeCompare(a.timestamp))
              .slice(0, 300)
          : latestCur.auditLogs;

        const latestEmailLower = normalizeEmailId(latestCur.session.email);
        const currentAcc = nextAccounts.find((a) => normalizeEmailId(a.email) === latestEmailLower);

        const freshDb: PortalDatabase = {
          students: nextStudents,
          teachers: nextTeachers,
          schedules: nextSchedules,
          accounts: nextAccounts,
          journals: nextJournals,
          grades: nextGrades,
          gradeMatrices: nextGradeMatrices,
          academicEvents: nextCalendar,
          auditLogs: nextAuditLogs,
          settings: finalSettings,
          session: {
            ...latestCur.session,
            userName: currentAcc?.name || latestCur.session.userName,
            userRole:
              latestEmailLower === DEFAULT_ADMIN_EMAIL
                ? 'Admin'
                : currentAcc?.role || latestCur.session.userRole,
            username: currentAcc?.username || latestCur.session.username,
            academicYear: keepLocalPeriod
              ? latestCur.session.academicYear
              : finalSettings.academicYear,
            semester: keepLocalPeriod ? latestCur.session.semester : finalSettings.semester,
          },
        };

        setDb(freshDb);
        if (caps.isAdmin) {
          void syncStaffScopesToFirestore(freshDb);
        }
        if (!caps.isReadOnlyMonitor) {
          await pushSnapshotToServer(freshDb, true);
        }
        syncSucceeded = true;
        return {
          ok: true,
          mode: 'cloud',
          message:
            'Data dan pengaturan berhasil disinkronkan dengan Cloud Firestore (Draft & Deploy sama).',
        };
      }

      // Credentials auth mode: refresh from /api/portal/state on active Node server
      const token = await getActiveBearerToken();
      if (!token) {
        return {
          ok: false,
          mode: 'server-only',
          message: 'Token sesi tidak ditemukan. Silakan masuk ulang.',
        };
      }

      const res = await fetch('/api/portal/state', {
        headers: { Authorization: `Bearer ${token}` },
      });
      const contentType = res.headers.get('content-type') || '';
      if (!res.ok || !contentType.includes('application/json')) {
        return {
          ok: false,
          mode: 'server-only',
          message:
            'Server sinkronisasi lokal (/api) tidak aktif pada hosting ini. Masuk via Akun Sekolah untuk sinkronisasi langsung ke Cloud Firestore.',
        };
      }

      const stateJson = (await res.json()) as {
        ok?: boolean;
        database?: {
          students?: Student[];
          teachers?: Teacher[];
          schedules?: TeachingSchedule[];
          accounts?: UserAccount[];
          journals?: JournalEntry[];
          grades?: GradeEntry[];
          gradeMatrices?: GradeMatrixConfig[];
          academicEvents?: AcademicCalendarEvent[];
          auditLogs?: AuditLogEntry[];
          settings?: SystemSettings;
        } | null;
        meta?: { lastLocalEditAt?: number; lastFirestoreSyncAt?: number };
      };

      if (stateJson.database) {
        const snapDb = stateJson.database;
        const latestCur = dbRef.current;
        const nextSettings = snapDb.settings
          ? normalizeSettings(snapDb.settings)
          : latestCur.settings;
        const keepLocalPeriod = localPeriodLockRef.current && !isSessionAdmin(latestCur.session);
        const fallbackYear = nextSettings.academicYear || createDefaultSettings().academicYear;
        const fallbackSem: SemesterType = nextSettings.semester === 'Genap' ? 'Genap' : 'Ganjil';

        const freshDb: PortalDatabase = {
          students: Array.isArray(snapDb.students)
            ? snapDb.students.map((s, idx) => normalizeStudent(s, idx))
            : latestCur.students,
          teachers: Array.isArray(snapDb.teachers)
            ? snapDb.teachers.map((t, idx) => normalizeTeacher(t, idx))
            : latestCur.teachers,
          schedules: Array.isArray(snapDb.schedules)
            ? snapDb.schedules.map((s, idx) => normalizeSchedule(s, idx, fallbackYear))
            : latestCur.schedules,
          accounts: Array.isArray(snapDb.accounts)
            ? snapDb.accounts.map((a) => normalizeAccount(a, nextSettings.defaultSchoolStampImage))
            : latestCur.accounts,
          journals: Array.isArray(snapDb.journals)
            ? snapDb.journals.map((j, idx) => normalizeJournal(j, idx, fallbackYear))
            : latestCur.journals,
          grades: Array.isArray(snapDb.grades)
            ? snapDb.grades.map((g, idx) => normalizeGrade(g, idx, fallbackYear))
            : latestCur.grades,
          gradeMatrices: Array.isArray(snapDb.gradeMatrices)
            ? snapDb.gradeMatrices.map((m, idx) => normalizeGradeMatrix(m, idx, fallbackYear))
            : latestCur.gradeMatrices || [],
          academicEvents: Array.isArray(snapDb.academicEvents)
            ? snapDb.academicEvents
                .map((ev, idx) => normalizeAcademicEvent(ev, idx, fallbackYear, fallbackSem))
                .sort((a, b) => a.startDate.localeCompare(b.startDate))
            : latestCur.academicEvents,
          auditLogs: Array.isArray(snapDb.auditLogs)
            ? snapDb.auditLogs
                .map((l, idx) => normalizeAuditLog(l, idx))
                .sort((a, b) => b.timestamp.localeCompare(a.timestamp))
                .slice(0, 300)
            : latestCur.auditLogs,
          settings: nextSettings,
          session: {
            ...latestCur.session,
            academicYear: keepLocalPeriod
              ? latestCur.session.academicYear
              : nextSettings.academicYear,
            semester: keepLocalPeriod ? latestCur.session.semester : nextSettings.semester,
          },
        };
        setDb(freshDb);
      }

      syncSucceeded = true;
      const lastLocal = Number(stateJson.meta?.lastLocalEditAt) || 0;
      const lastCloud = Number(stateJson.meta?.lastFirestoreSyncAt) || 0;
      if (lastLocal > lastCloud) {
        return {
          ok: true,
          mode: 'server-only',
          message:
            'Data dimuat ulang dari server. Perubahan dari login Username akan otomatis naik ke Cloud Firestore saat Admin masuk 1x via Akun Sekolah.',
        };
      }
      return {
        ok: true,
        mode: 'server-only',
        message: 'Data dan pengaturan berhasil disinkronkan dari snapshot server terbaru.',
      };
    } catch (err) {
      return {
        ok: false,
        mode: authModeRef.current === 'google' ? 'cloud' : 'server-only',
        message:
          err instanceof Error
            ? `Gagal menyinkronkan data: ${err.message}`
            : 'Gagal menyinkronkan data dengan Cloud Firestore.',
      };
    } finally {
      syncingNowRef.current = false;
      endSyncIndicator(syncSucceeded);
    }
  }, [
    beginSyncIndicator,
    endSyncIndicator,
    getActiveBearerToken,
    promoteLocalServerEditsToFirestore,
    pushSnapshotToServer,
    syncAdminCredentialsWithCloud,
    syncStaffScopesToFirestore,
  ]);

  useEffect(() => {
    if (typeof window === 'undefined') return;
    let timer: number | null = null;
    const handleOnline = () => {
      if (!dbRef.current.session.isLoggedIn) return;
      if (timer !== null) window.clearTimeout(timer);
      timer = window.setTimeout(() => {
        if (dbRef.current.session.isLoggedIn && !syncingNowRef.current) {
          void syncDatabaseNow();
        }
      }, 1500);
    };
    window.addEventListener('online', handleOnline);
    return () => {
      window.removeEventListener('online', handleOnline);
      if (timer !== null) window.clearTimeout(timer);
    };
  }, [syncDatabaseNow]);

  const loginWithGoogle = useCallback(
    async (academicYear: string, semester: SemesterType, applyPeriodOverride = false) => {
      sessionOverrideRef.current = {
        academicYear,
        semester,
        applyOverride: Boolean(applyPeriodOverride),
      };
      setSigningIn(true);
      try {
        await signInWithPopup(auth, googleAuthProvider);
      } catch (err) {
        const code =
          typeof err === 'object' && err !== null && 'code' in err
            ? String((err as { code?: unknown }).code || '')
            : '';
        if (code === 'auth/unauthorized-domain') {
          const host =
            typeof window !== 'undefined' ? window.location.hostname : 'domain ini';
          throw new Error(
            `Domain "${host}" belum diizinkan di Firebase Authentication. Tambahkan "${host}" pada Firebase Console → Authentication → Settings → Authorized domains.`
          );
        }
        if (code === 'auth/popup-closed-by-user') {
          throw new Error('Jendela login akun sekolah ditutup sebelum proses selesai.');
        }
        if (code === 'auth/popup-blocked') {
          throw new Error(
            'Pop-up login diblokir oleh browser. Izinkan pop-up untuk situs ini lalu coba lagi.'
          );
        }
        throw err;
      } finally {
        setSigningIn(false);
      }
    },
    []
  );

  const loginWithCredentials = useCallback(
    async (
      username: string,
      password: string,
      academicYear: string,
      semester: SemesterType,
      applyPeriodOverride = false
    ) => {
      setSigningIn(true);
      try {
        const res = await fetch('/api/auth/login-credentials', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ username, password, academicYear, semester }),
        });

        const rawText = await res.text();
        let json: {
          ok?: boolean;
          error?: string;
          token?: string;
          user?: {
            accountId: string;
            username: string;
            email: string;
            name: string;
            role: UserAccount['role'];
            nip: string;
          };
          snapshot?: {
            database?: {
              students?: Student[];
              teachers?: Teacher[];
              schedules?: TeachingSchedule[];
              accounts?: UserAccount[];
              journals?: JournalEntry[];
              grades?: GradeEntry[];
              gradeMatrices?: GradeMatrixConfig[];
              academicEvents?: AcademicCalendarEvent[];
              auditLogs?: AuditLogEntry[];
              settings?: SystemSettings;
            } | null;
          };
        } | null = null;

        try {
          json = rawText ? JSON.parse(rawText) : null;
        } catch {
          json = null;
        }

        if (!json) {
          throw new Error(
            'Server login Username & Password (/api) tidak aktif pada hosting ini. Gunakan mode "Masuk menggunakan Akun Sekolah" atau deploy aplikasi secara full-stack (Cloud Run / Node server).'
          );
        }

        if (!res.ok || !json.ok || !json.token || !json.user) {
          if (res.status === 503) {
            setServerHasCredentials(false);
            serverCredentialsCountRef.current = 0;
          }
          throw new Error(json.error || 'Gagal masuk dengan username dan password.');
        }

        cleanupListeners();
        authModeRef.current = 'credentials';
        localTokenRef.current = json.token;
        setServerHasCredentials(true);
        serverCredentialsCountRef.current = Math.max(serverCredentialsCountRef.current || 0, 1);
        setAccessDeniedMessage(null);
        setPendingUserEmail(null);

        const snapDb = json.snapshot?.database;
        const baseSettings = snapDb?.settings || createDefaultSettings();
        const fallbackYear = createDefaultSettings().academicYear;
        const resolvedYear =
          applyPeriodOverride && academicYear
            ? academicYear
            : baseSettings.academicYear || academicYear || fallbackYear;
        const resolvedSem =
          applyPeriodOverride && semester
            ? semester
            : baseSettings.semester || semester || 'Ganjil';
        const existingMasterYears = Array.isArray(baseSettings.masterAcademicYears)
          ? baseSettings.masterAcademicYears
          : createDefaultSettings().masterAcademicYears;
        const mergedSettings = normalizeSettings({
          ...baseSettings,
          academicYear: resolvedYear,
          semester: resolvedSem,
          masterAcademicYears: existingMasterYears.includes(resolvedYear)
            ? existingMasterYears
            : [...existingMasterYears, resolvedYear],
        });

        const accountsList = Array.isArray(snapDb?.accounts)
          ? snapDb.accounts.map((a) => normalizeAccount(a, mergedSettings.defaultSchoolStampImage))
          : [];

        const hasSelf = accountsList.some((a) => a.id === json.user!.accountId);
        const finalAccounts = hasSelf
          ? accountsList
          : [
              ...accountsList,
              normalizeAccount(
                {
                  id: json.user.accountId,
                  name: json.user.name,
                  email: json.user.email,
                  username: json.user.username,
                  hasPassword: true,
                  role: json.user.role,
                  nip: json.user.nip,
                  status: 'Aktif',
                  lastLogin: new Date().toISOString().slice(0, 16).replace('T', ' '),
                },
                mergedSettings.defaultSchoolStampImage
              ),
            ];

        const normalizedSchedules = Array.isArray(snapDb?.schedules)
          ? snapDb.schedules.map((s, idx) => normalizeSchedule(s, idx, mergedSettings.academicYear))
          : [];
        const normalizedJournals = Array.isArray(snapDb?.journals)
          ? snapDb.journals.map((j, idx) => normalizeJournal(j, idx, mergedSettings.academicYear))
          : [];
        const normalizedGrades = Array.isArray(snapDb?.grades)
          ? snapDb.grades.map((g, idx) => normalizeGrade(g, idx, mergedSettings.academicYear))
          : [];
        const normalizedGradeMatrices = Array.isArray(snapDb?.gradeMatrices)
          ? snapDb.gradeMatrices.map((m, idx) =>
              normalizeGradeMatrix(m, idx, mergedSettings.academicYear)
            )
          : [];
        const normalizedAcademicEvents = Array.isArray(snapDb?.academicEvents)
          ? snapDb.academicEvents
              .map((ev, idx) =>
                normalizeAcademicEvent(ev, idx, mergedSettings.academicYear, mergedSettings.semester)
              )
              .sort((a, b) => a.startDate.localeCompare(b.startDate))
          : [];
        const normalizedAuditLogs = Array.isArray(snapDb?.auditLogs)
          ? snapDb.auditLogs
              .map((l, idx) => normalizeAuditLog(l, idx))
              .sort((a, b) => b.timestamp.localeCompare(a.timestamp))
              .slice(0, 300)
          : [];

        const extraYears = addMissingAcademicYearsToMaster(
          mergedSettings.masterAcademicYears,
          [
            ...normalizedSchedules.map((s) => s.academicYear),
            ...normalizedJournals.map((j) => j.academicYear),
            ...normalizedGrades.map((g) => g.academicYear),
            ...normalizedGradeMatrices.map((m) => m.academicYear),
          ]
        );
        const finalMergedSettings = extraYears
          ? { ...mergedSettings, masterAcademicYears: extraYears }
          : mergedSettings;

        const nextDb: PortalDatabase = {
          students: Array.isArray(snapDb?.students)
            ? snapDb.students.map((s, idx) => normalizeStudent(s, idx))
            : [],
          teachers: Array.isArray(snapDb?.teachers)
            ? snapDb.teachers.map((t, idx) => normalizeTeacher(t, idx))
            : [],
          schedules: normalizedSchedules,
          accounts: finalAccounts,
          journals: normalizedJournals,
          grades: normalizedGrades,
          gradeMatrices: normalizedGradeMatrices,
          academicEvents: normalizedAcademicEvents,
          auditLogs: normalizedAuditLogs,
          settings: finalMergedSettings,
          session: {
            isLoggedIn: true,
            authMethod: 'credentials',
            accountId: json.user.accountId,
            username: json.user.username,
            email: json.user.email,
            userName: json.user.name,
            userRole: json.user.role,
            academicYear: mergedSettings.academicYear,
            semester: mergedSettings.semester,
          },
        };

        localPeriodLockRef.current = Boolean(
          applyPeriodOverride && !isSessionAdmin(nextDb.session)
        );
        setDb(nextDb);
        if (applyPeriodOverride && isSessionAdmin(nextDb.session)) {
          void pushSnapshotToServer(nextDb);
        }
        setDataLoading(false);
        setAuthLoading(false);
      } finally {
        setSigningIn(false);
      }
    },
    [cleanupListeners, pushSnapshotToServer]
  );

  const logout = useCallback(async () => {
    const wasGoogleAuth = authModeRef.current === 'google' && Boolean(auth.currentUser);
    const currentUserSnapshot = auth.currentUser;
    const currentDbSnapshot = dbRef.current;

    if (wasGoogleAuth && currentUserSnapshot && isSessionAdmin(currentDbSnapshot.session)) {
      try {
        await Promise.race([
          Promise.all([
            syncAdminCredentialsWithCloud(currentUserSnapshot),
            pushSnapshotToServer(currentDbSnapshot, true),
          ]),
          new Promise<void>((resolve) => window.setTimeout(resolve, 2500)),
        ]);
      } catch {
        // Non-fatal on logout
      }
    }

    cleanupListeners();
    sessionOverrideRef.current = {};
    localPeriodLockRef.current = false;
    localTokenRef.current = null;
    authModeRef.current = 'none';
    initialServerSyncedRef.current = false;
    autoSyncedTeachersRef.current = false;
    setAccessDeniedMessage(null);
    setPendingUserEmail(null);
    if (auth.currentUser) {
      await signOut(auth);
    } else {
      const emptyDb = createEmptyDatabase();
      const prevSettings = currentDbSnapshot.settings;
      setDb({
        ...emptyDb,
        settings: normalizeSettings({
          ...emptyDb.settings,
          academicYear: prevSettings.academicYear,
          semester: prevSettings.semester,
          masterAcademicYears: prevSettings.masterAcademicYears,
          themeId: prevSettings.themeId,
          identity: prevSettings.identity,
        }),
        session: {
          ...emptyDb.session,
          academicYear: prevSettings.academicYear,
          semester: prevSettings.semester,
        },
      });
      void applyPublicIdentity();
    }
  }, [applyPublicIdentity, cleanupListeners, pushSnapshotToServer, syncAdminCredentialsWithCloud]);

  const persistAuditLogAsync = useCallback(async (entry: AuditLogEntry | null): Promise<void> => {
    if (!entry || authModeRef.current !== 'google' || !auth.currentUser) return;
    try {
      await setDoc(doc(firestoreDb, 'audit_logs', entry.id), {
        ...stripUndefined(entry),
        serverCreatedAt: serverTimestamp(),
        serverUpdatedAt: serverTimestamp(),
      });
    } catch {
      // Non-fatal: audit log write failure must never abort primary data operations
    }
  }, []);

  // Journals
  const upsertJournal = useCallback(
    (entry: JournalEntry) => {
      const cur = dbRef.current;
      const roleScope = resolveUserRoleScope(cur);
      if (!roleScope.caps.canWriteJournals) {
        return;
      }
      const isAdminUser = roleScope.caps.isAdmin;
      const safeId = toFirestoreSafeId(entry.id);
      const existing = cur.journals.find((j) => j.id === safeId);
      const existsLocally = Boolean(existing);
      const fallbackYear = cur.session.academicYear || cur.settings.academicYear || createDefaultSettings().academicYear;
      const fallbackSem: SemesterType = cur.session.semester || cur.settings.semester || 'Ganjil';
      const cleanEntry = normalizeJournal(
        {
          ...entry,
          id: safeId,
          academicYear: entry.academicYear || existing?.academicYear || fallbackYear,
          semester: entry.semester || existing?.semester || fallbackSem,
          createdAt: existing ? existing.createdAt : entry.createdAt,
        },
        0,
        fallbackYear
      );

      if (!isAdminUser) {
        if (!roleScope.canWriteJournalFor(cleanEntry.className, cleanEntry.subject)) {
          return;
        }
        if (existing && !roleScope.canWriteJournalFor(existing.className, existing.subject)) {
          return;
        }
      }

      const nextYears = isAdminUser
        ? addMissingAcademicYearsToMaster(cur.settings.masterAcademicYears, [
            cleanEntry.academicYear,
          ])
        : null;

      const baseNextDb: PortalDatabase = {
        ...cur,
        journals: existsLocally
          ? cur.journals.map((j) => (j.id === safeId ? cleanEntry : j))
          : [cleanEntry, ...cur.journals],
        settings: nextYears
          ? { ...cur.settings, masterAcademicYears: nextYears }
          : cur.settings,
      };
      const statusLabel = cleanEntry.status === 'Direncanakan' ? 'rencana jurnal' : 'jurnal';
      const auditEntry = buildAuditLogEntry(cur, {
        action: existsLocally ? 'update' : 'create',
        entityType: 'journal',
        entityId: safeId,
        summary: `${existsLocally ? 'Memperbarui' : 'Mencatat'} ${statusLabel} ${cleanEntry.className} • ${cleanEntry.subject} (${cleanEntry.date})`,
        academicYear: cleanEntry.academicYear,
        semester: cleanEntry.semester,
      });
      const nextDb = appendAuditLogToDb(baseNextDb, auditEntry);
      setDb(nextDb);

      if (authModeRef.current === 'credentials') {
        void trackSyncWrite(() => pushSnapshotToServer(nextDb), false);
        return;
      }

      void trackSyncWrite(async () => {
        try {
          const docRef = doc(firestoreDb, 'journals', safeId);
          const snap = await getDoc(docRef);
          if (snap.exists()) {
            const remoteCreatedAt =
              typeof snap.data()?.createdAt === 'string' && snap.data().createdAt
                ? (snap.data().createdAt as string)
                : cleanEntry.createdAt;
            await updateDoc(docRef, {
              ...stripUndefined({ ...cleanEntry, createdAt: remoteCreatedAt }),
              serverUpdatedAt: serverTimestamp(),
            });
          } else {
            await setDoc(docRef, {
              ...stripUndefined(cleanEntry),
              serverCreatedAt: serverTimestamp(),
              serverUpdatedAt: serverTimestamp(),
            });
          }
          if (nextYears && isAdminUser) {
            const settingsRef = doc(firestoreDb, 'settings', 'global');
            const settingsSnap = await getDoc(settingsRef);
            if (settingsSnap.exists()) {
              await updateDoc(settingsRef, {
                masterAcademicYears: nextYears,
                serverUpdatedAt: serverTimestamp(),
              });
            }
          }
          await persistAuditLogAsync(auditEntry);
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(
            err,
            existsLocally ? OperationType.UPDATE : OperationType.CREATE,
            `journals/${safeId}`
          );
        }
      });
    },
    [persistAuditLogAsync, pushSnapshotToServer, reportFirestoreError, trackSyncWrite]
  );

  const importJournalsBatch = useCallback(
    (incoming: Omit<JournalEntry, 'id' | 'createdAt'>[]) => {
      const cur = dbRef.current;
      const roleScope = resolveUserRoleScope(cur);
      if (!roleScope.caps.canWriteJournals) {
        return 0;
      }
      const isAdminUser = roleScope.caps.isAdmin;
      const createdEntries: JournalEntry[] = [];
      const newClasses = new Set(cur.settings.masterClasses);
      const newSubjects = new Set(cur.settings.masterSubjects);
      const fallbackYear = cur.session.academicYear || cur.settings.academicYear || createDefaultSettings().academicYear;
      const fallbackSem: SemesterType = cur.session.semester || cur.settings.semester || 'Ganjil';

      incoming.forEach((item, idx) => {
        if (!item.topic.trim() || !item.className.trim()) return;
        const id = `jrn-${Date.now()}-${idx}-${Math.random().toString(36).slice(2, 6)}`;
        const entry = normalizeJournal(
          {
            ...item,
            id,
            academicYear: item.academicYear || fallbackYear,
            semester: item.semester === 'Genap' ? 'Genap' : item.semester === 'Ganjil' ? 'Ganjil' : fallbackSem,
            createdAt: new Date().toISOString(),
          },
          idx,
          fallbackYear
        );
        if (!isAdminUser && !roleScope.canWriteJournalFor(entry.className, entry.subject)) {
          return;
        }
        if (isAdminUser) {
          newClasses.add(entry.className);
          if (entry.subject) newSubjects.add(entry.subject);
        }
        createdEntries.push(entry);
      });

      if (createdEntries.length === 0) return 0;

      const updatedClasses = isAdminUser ? Array.from(newClasses).slice(0, 100) : cur.settings.masterClasses;
      const updatedSubjects = isAdminUser ? Array.from(newSubjects).slice(0, 100) : cur.settings.masterSubjects;
      const updatedYears = isAdminUser
        ? addMissingAcademicYearsToMaster(
            cur.settings.masterAcademicYears,
            createdEntries.map((e) => e.academicYear)
          )
        : null;

      const baseNextDb: PortalDatabase = {
        ...cur,
        journals: [...createdEntries.reverse(), ...cur.journals],
        settings: isAdminUser
          ? {
              ...cur.settings,
              masterClasses: updatedClasses,
              masterSubjects: updatedSubjects,
              masterAcademicYears: updatedYears || cur.settings.masterAcademicYears,
            }
          : cur.settings,
      };
      const plannedImportCount = createdEntries.filter((e) => e.status === 'Direncanakan').length;
      const auditEntry = buildAuditLogEntry(cur, {
        action: 'import',
        entityType: 'journal',
        entityId: 'batch',
        summary:
          plannedImportCount > 0
            ? `Mengimpor ${createdEntries.length} jurnal (${plannedImportCount} rencana/draft)`
            : `Mengimpor ${createdEntries.length} jurnal mengajar`,
        academicYear: fallbackYear,
        semester: fallbackSem,
      });
      const nextDb = appendAuditLogToDb(baseNextDb, auditEntry);
      setDb(nextDb);

      if (authModeRef.current === 'credentials') {
        void trackSyncWrite(() => pushSnapshotToServer(nextDb), false);
        return createdEntries.length;
      }

      void trackSyncWrite(async () => {
        try {
          const ops: BatchWriteOp[] = createdEntries.map((entry) => ({
            type: 'set',
            collectionName: 'journals',
            docId: entry.id,
            data: {
              ...entry,
              serverCreatedAt: serverTimestamp(),
              serverUpdatedAt: serverTimestamp(),
            },
          }));
          if (isAdminUser) {
            const settingsSnap = await getDoc(doc(firestoreDb, 'settings', 'global'));
            if (settingsSnap.exists()) {
              ops.push({
                type: 'update',
                collectionName: 'settings',
                docId: 'global',
                data: {
                  masterClasses: updatedClasses,
                  masterSubjects: updatedSubjects,
                  ...(updatedYears ? { masterAcademicYears: updatedYears } : {}),
                  serverUpdatedAt: serverTimestamp(),
                },
              });
            }
          }
          await commitBatchChunked(ops);
          await persistAuditLogAsync(auditEntry);
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(err, OperationType.WRITE, 'journals');
        }
      });

      return createdEntries.length;
    },
    [persistAuditLogAsync, pushSnapshotToServer, reportFirestoreError, trackSyncWrite]
  );

  const deleteJournals = useCallback(
    (ids: string[]) => {
      if (ids.length === 0) return;
      const cur = dbRef.current;
      const roleScope = resolveUserRoleScope(cur);
      if (!roleScope.caps.canWriteJournals) {
        return;
      }
      const isAdminUser = roleScope.caps.isAdmin;
      const reqIdSet = new Set(ids);
      const allowedIds = cur.journals
        .filter((j) => reqIdSet.has(j.id) && (isAdminUser || roleScope.canWriteJournalFor(j.className, j.subject)))
        .map((j) => j.id);
      if (allowedIds.length === 0) return;

      const idSet = new Set(allowedIds);
      const baseNextDb: PortalDatabase = {
        ...cur,
        journals: cur.journals.filter((j) => !idSet.has(j.id)),
      };
      const auditEntry = buildAuditLogEntry(cur, {
        action: 'delete',
        entityType: 'journal',
        entityId: 'batch',
        summary: `Menghapus ${allowedIds.length} jurnal mengajar`,
      });
      const nextDb = appendAuditLogToDb(baseNextDb, auditEntry);
      setDb(nextDb);

      if (authModeRef.current === 'credentials') {
        void trackSyncWrite(() => pushSnapshotToServer(nextDb), false);
        return;
      }

      const ops: BatchWriteOp[] = allowedIds.map((id) => ({
        type: 'delete',
        collectionName: 'journals',
        docId: id,
      }));
      void trackSyncWrite(async () => {
        try {
          await commitBatchChunked(ops);
          await persistAuditLogAsync(auditEntry);
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(err, OperationType.DELETE, 'journals');
        }
      });
    },
    [persistAuditLogAsync, pushSnapshotToServer, reportFirestoreError, trackSyncWrite]
  );

  const batchUpdateJournals = useCallback(
    (updatedJournals: JournalEntry[]) => {
      if (updatedJournals.length === 0) return;
      const cur = dbRef.current;
      const roleScope = resolveUserRoleScope(cur);
      if (!roleScope.caps.canWriteJournals) {
        return;
      }
      const isAdminUser = roleScope.caps.isAdmin;
      const existingMap = new Map(cur.journals.map((j) => [j.id, j]));
      const fallbackYear = cur.session.academicYear || cur.settings.academicYear || '2025/2026';
      const fallbackSem: SemesterType = cur.session.semester || cur.settings.semester || 'Ganjil';
      const sanitized = updatedJournals
        .map((j, idx) => {
          const existing = existingMap.get(j.id);
          return normalizeJournal(
            {
              ...j,
              academicYear: j.academicYear || existing?.academicYear || fallbackYear,
              semester: j.semester || existing?.semester || fallbackSem,
              createdAt: existing ? existing.createdAt : j.createdAt,
            },
            idx
          );
        })
        .filter((j) => {
          if (isAdminUser) return true;
          const existing = existingMap.get(j.id);
          if (!roleScope.canWriteJournalFor(j.className, j.subject)) return false;
          if (
            existing &&
            !isShiftedJournalEntry(existing) &&
            !roleScope.canWriteJournalFor(existing.className, existing.subject)
          ) {
            return false;
          }
          return true;
        });
      if (sanitized.length === 0) return;
      const map = new Map(sanitized.map((j) => [j.id, j]));
      const nextJournals = cur.journals.map((j) => map.get(j.id) ?? j);

      // If any previously shifted journals were repaired by Admin, clean stray jamKe/className entries from masterClasses/masterSubjects
      let nextSettings = cur.settings;
      let settingsChanged = false;
      if (isAdminUser) {
        const repairedPairs = sanitized
          .map((j) => ({ next: j, prev: existingMap.get(j.id) }))
          .filter(
            (p): p is { next: JournalEntry; prev: JournalEntry } =>
              Boolean(p.prev && isShiftedJournalEntry(p.prev) && !isShiftedJournalEntry(p.next))
          );
        if (repairedPairs.length > 0) {
          const strayClassTokens = new Set(repairedPairs.map((p) => p.prev.className.trim()));
          const straySubjTokens = new Set(
            repairedPairs.map((p) => p.prev.subject.trim().toLowerCase())
          );
          const activeClassSet = new Set([
            ...cur.students.map((s) => s.className.trim()),
            ...cur.schedules.map((sc) => sc.className.trim()),
            ...nextJournals.map((j) => j.className.trim()),
          ]);
          const activeSubjectSet = new Set([
            ...cur.teachers.flatMap((t) => getTeacherSubjects(t).map((s) => s.trim().toLowerCase())),
            ...cur.schedules.map((sc) => sc.subject.trim().toLowerCase()),
            ...nextJournals.map((j) => j.subject.trim().toLowerCase()),
          ]);
          const cleanedClasses = cur.settings.masterClasses.filter(
            (c) => !strayClassTokens.has(c.trim()) || activeClassSet.has(c.trim())
          );
          const cleanedSubjects = cur.settings.masterSubjects.filter(
            (s) =>
              !straySubjTokens.has(s.trim().toLowerCase()) ||
              activeSubjectSet.has(s.trim().toLowerCase())
          );
          if (
            cleanedClasses.length !== cur.settings.masterClasses.length ||
            cleanedSubjects.length !== cur.settings.masterSubjects.length
          ) {
            nextSettings = {
              ...cur.settings,
              masterClasses: cleanedClasses,
              masterSubjects: cleanedSubjects,
            };
            settingsChanged = true;
          }
        }
      }

      const baseNextDb: PortalDatabase = {
        ...cur,
        journals: nextJournals,
        settings: nextSettings,
      };
      const auditEntry = buildAuditLogEntry(cur, {
        action: 'update',
        entityType: 'journal',
        entityId: 'batch',
        summary: `Memperbarui massal ${sanitized.length} jurnal mengajar`,
        academicYear: fallbackYear,
        semester: fallbackSem,
      });
      const nextDb = appendAuditLogToDb(baseNextDb, auditEntry);
      setDb(nextDb);

      if (authModeRef.current === 'credentials') {
        void trackSyncWrite(() => pushSnapshotToServer(nextDb), false);
        return;
      }

      const ops: BatchWriteOp[] = sanitized.map((j) => ({
        type: 'update',
        collectionName: 'journals',
        docId: j.id,
        data: {
          ...j,
          serverUpdatedAt: serverTimestamp(),
        },
      }));
      void trackSyncWrite(async () => {
        try {
          if (settingsChanged && isAdminUser) {
            const settingsSnap = await getDoc(doc(firestoreDb, 'settings', 'global'));
            if (settingsSnap.exists()) {
              ops.push({
                type: 'update',
                collectionName: 'settings',
                docId: 'global',
                data: {
                  masterClasses: nextSettings.masterClasses,
                  masterSubjects: nextSettings.masterSubjects,
                  serverUpdatedAt: serverTimestamp(),
                },
              });
            }
          }
          await commitBatchChunked(ops);
          await persistAuditLogAsync(auditEntry);
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(err, OperationType.UPDATE, 'journals');
        }
      });
    },
    [persistAuditLogAsync, pushSnapshotToServer, reportFirestoreError, trackSyncWrite]
  );

  const importAttendanceBatch = useCallback(
    (sessions: AttendanceImportSessionInput[]): AttendanceImportBatchResult => {
      if (sessions.length === 0) {
        return { updatedCount: 0, createdCount: 0, totalStudentStatuses: 0 };
      }
      const cur = dbRef.current;
      const roleScope = resolveUserRoleScope(cur);
      if (!roleScope.caps.canWriteJournals) {
        return { updatedCount: 0, createdCount: 0, totalStudentStatuses: 0 };
      }
      const isAdminUser = roleScope.caps.isAdmin;
      const targetYear =
        (cur.session.academicYear || cur.settings.academicYear || createDefaultSettings().academicYear).trim();
      const targetSem: SemesterType =
        cur.session.semester || cur.settings.semester || 'Ganjil';
      const periodStudents = getStudentsForPeriod(cur.students, cur.settings, targetYear, targetSem);
      const periodMaster = resolvePeriodMasterConfig(cur.settings, targetYear, targetSem);
      const specialMemberships =
        periodMaster.specialClassMemberships || cur.settings.specialClassMemberships;

      const journalMap = new Map<string, JournalEntry>(
        cur.journals.map((j) => [j.id, j])
      );
      const updatedMap = new Map<string, JournalEntry>();
      const createdMap = new Map<string, JournalEntry>();
      const touchedClasses = new Set<string>();
      const newClasses = new Set(cur.settings.masterClasses);
      const newSubjects = new Set(cur.settings.masterSubjects);
      let totalStudentStatuses = 0;

      const findMatchingJournal = (
        existingId: string | undefined,
        cls: string,
        subjLower: string,
        isoDate: string,
        jam: string
      ): JournalEntry | undefined => {
        if (existingId && journalMap.has(existingId)) {
          return journalMap.get(existingId);
        }
        const candidates = Array.from(journalMap.values()).filter(
          (j) =>
            j.academicYear === targetYear &&
            j.semester === targetSem &&
            areClassNamesEquivalent(j.className, cls) &&
            j.subject.trim().toLowerCase() === subjLower &&
            j.date === isoDate
        );
        if (candidates.length === 0) return undefined;
        if (jam) {
          const exactJam = candidates.find(
            (c) => (c.jamKe || '').trim().toLowerCase() === jam.toLowerCase()
          );
          if (exactJam) return exactJam;
        }
        return candidates[0];
      };

      sessions.forEach((item, idx) => {
        const cleanClass = clampStr(item.className.trim(), 64);
        const cleanSubject = clampStr(item.subject.trim(), 120);
        const cleanDate = clampStr(normalizeDateToISO(item.date, ''), 32);
        const cleanJam = clampStr((item.jamKe || '').trim(), 32);
        if (!cleanClass || !cleanSubject || !cleanDate) return;

        if (!isAdminUser && !roleScope.canWriteJournalFor(cleanClass, cleanSubject)) {
          return;
        }

        const existing = findMatchingJournal(
          item.existingJournalId,
          cleanClass,
          cleanSubject.toLowerCase(),
          cleanDate,
          cleanJam
        );
        if (
          existing &&
          !isAdminUser &&
          !roleScope.canWriteJournalFor(existing.className, existing.subject)
        ) {
          return;
        }

        const classStudents = getStudentsForClass(
          periodStudents,
          cleanClass,
          specialMemberships
        );
        const baseAttendance: Record<string, AttendanceRecord> = existing
          ? { ...existing.attendance }
          : {};
        classStudents.forEach((s) => {
          if (!baseAttendance[s.id]) {
            baseAttendance[s.id] = { status: 'H', note: '' };
          }
        });

        let appliedCountForSession = 0;
        Object.entries(item.attendance || {}).forEach(([studentId, rec]) => {
          if (!studentId || !rec) return;
          const validStatus =
            rec.status === 'H' ||
            rec.status === 'S' ||
            rec.status === 'I' ||
            rec.status === 'A' ||
            rec.status === 'D'
              ? rec.status
              : 'H';
          baseAttendance[studentId] = {
            status: validStatus,
            note: clampStr((rec.note ?? baseAttendance[studentId]?.note ?? '').trim(), 300),
          };
          appliedCountForSession += 1;
        });

        if (appliedCountForSession === 0 && !existing) {
          return;
        }
        totalStudentStatuses += appliedCountForSession;
        touchedClasses.add(cleanClass);

        if (isAdminUser) {
          newClasses.add(cleanClass);
          newSubjects.add(cleanSubject);
        }

        if (existing) {
          const merged = normalizeJournal(
            {
              ...existing,
              jamKe: existing.jamKe || cleanJam || '1-2',
              topic:
                existing.topic && existing.topic !== '-'
                  ? existing.topic
                  : clampStr(item.topic.trim(), 300) || 'Pertemuan KBM',
              activity:
                existing.activity && existing.activity !== '-'
                  ? existing.activity
                  : clampStr((item.activity || '').trim(), 2000) || '-',
              attendance: baseAttendance,
              status: item.status || 'Terlaksana',
            },
            idx,
            targetYear
          );
          journalMap.set(existing.id, merged);
          updatedMap.set(existing.id, merged);
        } else {
          const newId = toFirestoreSafeId(
            `jrn-${Date.now()}-${idx}-${Math.random().toString(36).slice(2, 6)}`
          );
          const created = normalizeJournal(
            {
              id: newId,
              date: cleanDate,
              jamKe: cleanJam || '1-2',
              className: cleanClass,
              subject: cleanSubject,
              topic: clampStr(item.topic.trim(), 300) || 'Pertemuan KBM',
              activity: clampStr((item.activity || '').trim(), 2000) || '-',
              academicYear: targetYear,
              semester: targetSem,
              attendance: baseAttendance,
              status: item.status || 'Terlaksana',
              createdAt: new Date().toISOString(),
            },
            idx,
            targetYear
          );
          journalMap.set(created.id, created);
          createdMap.set(created.id, created);
        }
      });

      const updatedList = Array.from(updatedMap.values());
      const createdList = Array.from(createdMap.values());
      if (updatedList.length === 0 && createdList.length === 0) {
        return { updatedCount: 0, createdCount: 0, totalStudentStatuses: 0 };
      }

      const nextJournalList: JournalEntry[] = [
        ...createdList.slice().reverse(),
        ...cur.journals.map((j) => updatedMap.get(j.id) ?? j),
      ];
      const updatedClasses = isAdminUser
        ? Array.from(newClasses).slice(0, 100)
        : cur.settings.masterClasses;
      const updatedSubjects = isAdminUser
        ? Array.from(newSubjects).slice(0, 100)
        : cur.settings.masterSubjects;
      const updatedYears = isAdminUser
        ? addMissingAcademicYearsToMaster(cur.settings.masterAcademicYears, [targetYear])
        : null;

      const baseNextDb: PortalDatabase = {
        ...cur,
        journals: nextJournalList,
        settings: isAdminUser
          ? {
              ...cur.settings,
              masterClasses: updatedClasses,
              masterSubjects: updatedSubjects,
              masterAcademicYears: updatedYears || cur.settings.masterAcademicYears,
            }
          : cur.settings,
      };
      const classesSummary = Array.from(touchedClasses)
        .sort(compareClassNames)
        .join(', ');
      const auditEntry = buildAuditLogEntry(cur, {
        action: 'import',
        entityType: 'journal',
        entityId: 'attendance-batch',
        summary: `Mengimpor kehadiran ${updatedList.length + createdList.length} pertemuan (${totalStudentStatuses} status siswa) kelas ${classesSummary}`,
        academicYear: targetYear,
        semester: targetSem,
      });
      const nextDb = appendAuditLogToDb(baseNextDb, auditEntry);
      setDb(nextDb);

      if (authModeRef.current === 'credentials') {
        void trackSyncWrite(() => pushSnapshotToServer(nextDb), false);
        return {
          updatedCount: updatedList.length,
          createdCount: createdList.length,
          totalStudentStatuses,
        };
      }

      void trackSyncWrite(async () => {
        try {
          const ops: BatchWriteOp[] = [];
          const existingSnap = await getDocs(collection(firestoreDb, 'journals'));
          const existingIdSet = new Set(existingSnap.docs.map((d) => d.id));
          [...updatedList, ...createdList].forEach((entry) => {
            const existsInDb = existingIdSet.has(entry.id);
            ops.push({
              type: existsInDb ? 'update' : 'set',
              collectionName: 'journals',
              docId: entry.id,
              data: existsInDb
                ? { ...entry, serverUpdatedAt: serverTimestamp() }
                : {
                    ...entry,
                    serverCreatedAt: serverTimestamp(),
                    serverUpdatedAt: serverTimestamp(),
                  },
            });
          });
          if (isAdminUser) {
            const settingsSnap = await getDoc(doc(firestoreDb, 'settings', 'global'));
            if (settingsSnap.exists()) {
              ops.push({
                type: 'update',
                collectionName: 'settings',
                docId: 'global',
                data: {
                  masterClasses: updatedClasses,
                  masterSubjects: updatedSubjects,
                  ...(updatedYears ? { masterAcademicYears: updatedYears } : {}),
                  serverUpdatedAt: serverTimestamp(),
                },
              });
            }
          }
          await commitBatchChunked(ops);
          await persistAuditLogAsync(auditEntry);
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(err, OperationType.WRITE, 'importAttendanceBatch');
        }
      });

      return {
        updatedCount: updatedList.length,
        createdCount: createdList.length,
        totalStudentStatuses,
      };
    },
    [persistAuditLogAsync, pushSnapshotToServer, reportFirestoreError, trackSyncWrite]
  );

  const moveJournalsClass = useCallback(
    (params: {
      sourceClass: string;
      targetClass: string;
      journalIds?: string[];
      subject?: string;
      attendanceMapping: 'preserve_by_order' | 'reset_present';
      overwriteExisting?: boolean;
      deleteSource?: boolean;
    }): MoveJournalsClassResult => {
      const cur = dbRef.current;
      const roleScope = resolveUserRoleScope(cur);
      if (!roleScope.caps.canWriteJournals) {
        return { movedCount: 0, skippedConflict: 0, deletedSourceCount: 0, skippedForbidden: 0 };
      }
      const isAdminUser = roleScope.caps.isAdmin;
      const cleanSource = clampStr(params.sourceClass.trim(), 64);
      const cleanTarget = clampStr(params.targetClass.trim(), 64);
      if (
        !cleanSource ||
        !cleanTarget ||
        cleanSource.toLowerCase() === cleanTarget.toLowerCase()
      ) {
        return { movedCount: 0, skippedConflict: 0, deletedSourceCount: 0, skippedForbidden: 0 };
      }

      const targetYear =
        (cur.session.academicYear || cur.settings.academicYear || createDefaultSettings().academicYear).trim();
      const targetSem: SemesterType =
        cur.session.semester || cur.settings.semester || 'Ganjil';
      const idSet =
        params.journalIds && params.journalIds.length > 0 ? new Set(params.journalIds) : null;
      const subjectFilterLower = (params.subject || '').trim().toLowerCase();
      const overwriteExisting = Boolean(params.overwriteExisting);
      const deleteSource = params.deleteSource !== false;

      const candidateJournals = cur.journals.filter((j) => {
        if (j.academicYear !== targetYear || j.semester !== targetSem) return false;
        if (!areClassNamesEquivalent(j.className, cleanSource)) return false;
        if (idSet && !idSet.has(j.id)) return false;
        if (
          subjectFilterLower &&
          subjectFilterLower !== 'all' &&
          j.subject.trim().toLowerCase() !== subjectFilterLower
        ) {
          return false;
        }
        return true;
      });

      if (candidateJournals.length === 0) {
        return { movedCount: 0, skippedConflict: 0, deletedSourceCount: 0, skippedForbidden: 0 };
      }

      const periodStudents = getStudentsForPeriod(cur.students, cur.settings, targetYear, targetSem);
      const periodMaster = resolvePeriodMasterConfig(cur.settings, targetYear, targetSem);
      const specialMemberships =
        periodMaster.specialClassMemberships || cur.settings.specialClassMemberships;

      const sourceStudents = getStudentsForClass(
        periodStudents,
        cleanSource,
        specialMemberships
      ).sort(compareStudentsByClassAndAbsent);
      const targetStudents = getStudentsForClass(
        periodStudents,
        cleanTarget,
        specialMemberships
      ).sort(compareStudentsByClassAndAbsent);

      const journalMap = new Map<string, JournalEntry>(
        cur.journals.map((j) => [j.id, j])
      );
      const upsertedJournals: JournalEntry[] = [];
      const createdJournals: JournalEntry[] = [];
      const deletedIds: string[] = [];
      let skippedConflict = 0;
      let skippedForbidden = 0;
      const nowIso = new Date().toISOString();

      const buildTargetAttendance = (oldAtt: Record<string, AttendanceRecord>) => {
        const nextAtt: Record<string, AttendanceRecord> = {};
        const matchedTargetIds = new Set<string>();
        targetStudents.forEach((st) => {
          const direct = oldAtt[st.id];
          if (direct) {
            nextAtt[st.id] = {
              status: direct.status,
              note: clampStr(direct.note || '', 300),
            };
            matchedTargetIds.add(st.id);
          } else {
            nextAtt[st.id] = { status: 'H', note: '' };
          }
        });

        if (params.attendanceMapping === 'preserve_by_order') {
          sourceStudents.forEach((srcStu, srcIdx) => {
            if (matchedTargetIds.has(srcStu.id)) return;
            const srcRec = oldAtt[srcStu.id];
            if (!srcRec) return;

            const absKey = (srcStu.absentNo || '').trim().replace(/^0+/, '');
            let tgtStu =
              absKey
                ? targetStudents.find(
                    (t) =>
                      !matchedTargetIds.has(t.id) &&
                      (t.absentNo || '').trim().replace(/^0+/, '') === absKey
                  )
                : undefined;

            if (!tgtStu && srcIdx < targetStudents.length && !matchedTargetIds.has(targetStudents[srcIdx].id)) {
              tgtStu = targetStudents[srcIdx];
            }

            if (tgtStu) {
              nextAtt[tgtStu.id] = {
                status: srcRec.status,
                note: clampStr(srcRec.note || '', 300),
              };
              matchedTargetIds.add(tgtStu.id);
            }
          });
        }
        return nextAtt;
      };

      candidateJournals.forEach((oldEntry, idx) => {
        if (
          !isAdminUser &&
          (!roleScope.canWriteJournalFor(oldEntry.className, oldEntry.subject) ||
            !roleScope.canWriteJournalFor(cleanTarget, oldEntry.subject))
        ) {
          skippedForbidden += 1;
          return;
        }

        const conflictEntry = Array.from(journalMap.values()).find(
          (j) =>
            j.id !== oldEntry.id &&
            j.academicYear === targetYear &&
            j.semester === targetSem &&
            areClassNamesEquivalent(j.className, cleanTarget) &&
            j.date === oldEntry.date &&
            j.subject.trim().toLowerCase() === oldEntry.subject.trim().toLowerCase() &&
            (j.jamKe || '').trim().toLowerCase() === (oldEntry.jamKe || '').trim().toLowerCase()
        );

        if (conflictEntry && !overwriteExisting) {
          skippedConflict += 1;
          return;
        }

        const nextAttendance = buildTargetAttendance(oldEntry.attendance || {});

        if (conflictEntry) {
          const updatedTarget = normalizeJournal(
            {
              ...conflictEntry,
              topic: oldEntry.topic || conflictEntry.topic,
              activity: oldEntry.activity || conflictEntry.activity,
              status: oldEntry.status || conflictEntry.status || 'Terlaksana',
              attendance: nextAttendance,
            },
            idx,
            targetYear
          );
          journalMap.set(conflictEntry.id, updatedTarget);
          upsertedJournals.push(updatedTarget);
        } else {
          const newId = toFirestoreSafeId(
            `jrn-${Date.now()}-${idx}-${Math.random().toString(36).slice(2, 6)}`
          );
          const migrated = normalizeJournal(
            {
              ...oldEntry,
              id: newId,
              className: cleanTarget,
              attendance: nextAttendance,
              createdAt: nowIso,
            },
            idx,
            targetYear
          );
          journalMap.set(migrated.id, migrated);
          upsertedJournals.push(migrated);
          createdJournals.push(migrated);
        }

        if (deleteSource) {
          journalMap.delete(oldEntry.id);
          deletedIds.push(oldEntry.id);
        }
      });

      if (upsertedJournals.length === 0) {
        return {
          movedCount: 0,
          skippedConflict,
          deletedSourceCount: 0,
          skippedForbidden,
        };
      }

      const deletedSet = new Set(deletedIds);
      const updatedMap = new Map(upsertedJournals.map((u) => [u.id, u]));
      const nextJournalList: JournalEntry[] = [
        ...createdJournals.slice().reverse(),
        ...cur.journals
          .filter((j) => !deletedSet.has(j.id))
          .map((j) => updatedMap.get(j.id) ?? j),
      ];

      const baseNextDb: PortalDatabase = {
        ...cur,
        journals: nextJournalList,
      };
      const auditEntry = buildAuditLogEntry(cur, {
        action: 'update',
        entityType: 'journal',
        entityId: 'move-class',
        summary: `${deleteSource ? 'Memindahkan' : 'Menyalin'} ${upsertedJournals.length} pertemuan kehadiran dari kelas "${cleanSource}" ke "${cleanTarget}"`,
        academicYear: targetYear,
        semester: targetSem,
      });
      const nextDb = appendAuditLogToDb(baseNextDb, auditEntry);
      setDb(nextDb);

      if (authModeRef.current === 'credentials') {
        void trackSyncWrite(() => pushSnapshotToServer(nextDb), false);
        return {
          movedCount: upsertedJournals.length,
          skippedConflict,
          deletedSourceCount: deletedIds.length,
          skippedForbidden,
        };
      }

      void trackSyncWrite(async () => {
        try {
          const ops: BatchWriteOp[] = [];
          const existingSnap = await getDocs(collection(firestoreDb, 'journals'));
          const existingIdSet = new Set(existingSnap.docs.map((d) => d.id));
          upsertedJournals.forEach((j) => {
            const existsInDb = existingIdSet.has(j.id);
            ops.push({
              type: existsInDb ? 'update' : 'set',
              collectionName: 'journals',
              docId: j.id,
              data: existsInDb
                ? { ...j, serverUpdatedAt: serverTimestamp() }
                : {
                    ...j,
                    serverCreatedAt: serverTimestamp(),
                    serverUpdatedAt: serverTimestamp(),
                  },
            });
          });
          deletedIds.forEach((jid) => {
            ops.push({ type: 'delete', collectionName: 'journals', docId: jid });
          });
          await commitBatchChunked(ops);
          await persistAuditLogAsync(auditEntry);
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(err, OperationType.WRITE, 'moveJournalsClass');
        }
      });

      return {
        movedCount: upsertedJournals.length,
        skippedConflict,
        deletedSourceCount: deletedIds.length,
        skippedForbidden,
      };
    },
    [persistAuditLogAsync, pushSnapshotToServer, reportFirestoreError, trackSyncWrite]
  );

  // Schedules
  const upsertSchedule = useCallback(
    (item: TeachingSchedule) => {
      const cur = dbRef.current;
      const roleScope = resolveUserRoleScope(cur);
      if (!roleScope.caps.canManageSchedules) {
        return;
      }
      const isAdminUser = roleScope.caps.isAdmin;
      const safeId = toFirestoreSafeId(item.id);
      const existing = cur.schedules.find((s) => s.id === safeId);
      const existsLocally = Boolean(existing);
      const fallbackYear = cur.session.academicYear || cur.settings.academicYear || createDefaultSettings().academicYear;
      const fallbackSem: SemesterType = cur.session.semester || cur.settings.semester || 'Ganjil';
      const defaultTeacherName = !isAdminUser
        ? roleScope.matchedTeacher?.name || cur.session.userName || item.teacherName
        : item.teacherName;
      const cleanItem = normalizeSchedule(
        {
          ...item,
          id: safeId,
          teacherName: (item.teacherName || defaultTeacherName || '').trim(),
          academicYear: item.academicYear || existing?.academicYear || fallbackYear,
          semester: item.semester || existing?.semester || fallbackSem,
        },
        0,
        fallbackYear
      );

      if (!isAdminUser) {
        if (!roleScope.isOwnSchedule(cleanItem)) return;
        if (existing && !roleScope.isOwnSchedule(existing)) return;
      }

      const baseline = resolveBaselinePeriod(cur.settings);
      const targetMaster = resolvePeriodMasterConfig(
        cur.settings,
        cleanItem.academicYear,
        cleanItem.semester
      );
      const nextYears = isAdminUser
        ? addMissingAcademicYearsToMaster(cur.settings.masterAcademicYears, [
            cleanItem.academicYear,
          ])
        : null;
      const nextClasses = isAdminUser
        ? addMissingClassesToMaster(targetMaster.masterClasses, [cleanItem.className])
        : null;
      const nextSubjects = isAdminUser
        ? addMissingSubjectsToMaster(targetMaster.masterSubjects, [cleanItem.subject])
        : null;

      let syncedTeacher: Teacher | null = null;
      const teacherNameLower = cleanItem.teacherName.trim().toLowerCase();
      const nextTeachers =
        isAdminUser && teacherNameLower && !isNonTeachingSubjectLabel(cleanItem.subject)
          ? cur.teachers.map((t) => {
              if (!doesRecordBelongToPeriod(t, cleanItem.academicYear, cleanItem.semester, baseline)) {
                return t;
              }
              if (t.name.trim().toLowerCase() !== teacherNameLower) return t;
              const res = assignClassToTeacherSubject(
                t,
                cleanItem.subject,
                cleanItem.className,
                true
              );
              if (res.changed) {
                const normalized = normalizeTeacher(res.teacher);
                syncedTeacher = normalized;
                return normalized;
              }
              return t;
            })
          : cur.teachers;

      const hasSettingsUpdate = isAdminUser && Boolean(nextYears || nextClasses || nextSubjects);
      const patchedSettings = hasSettingsUpdate
        ? patchActivePeriodMasterFields(
            {
              ...cur.settings,
              ...(nextYears ? { masterAcademicYears: nextYears } : {}),
            },
            {
              ...(nextClasses ? { masterClasses: nextClasses } : {}),
              ...(nextSubjects ? { masterSubjects: nextSubjects } : {}),
            },
            cleanItem.academicYear,
            cleanItem.semester
          )
        : cur.settings;

      const baseNextDb: PortalDatabase = {
        ...cur,
        schedules: existsLocally
          ? cur.schedules.map((s) => (s.id === safeId ? cleanItem : s))
          : [...cur.schedules, cleanItem],
        teachers: nextTeachers,
        settings: patchedSettings,
      };
      const auditEntry = buildAuditLogEntry(cur, {
        action: existsLocally ? 'update' : 'create',
        entityType: 'schedule',
        entityId: safeId,
        summary: `${existsLocally ? 'Memperbarui' : 'Menambah'} jadwal ${cleanItem.className} • ${cleanItem.subject} (${cleanItem.day})`,
        academicYear: cleanItem.academicYear,
        semester: cleanItem.semester,
      });
      const nextDb = appendAuditLogToDb(baseNextDb, auditEntry);
      setDb(nextDb);

      if (authModeRef.current === 'credentials') {
        void trackSyncWrite(() => pushSnapshotToServer(nextDb), false);
        return;
      }

      void trackSyncWrite(async () => {
        try {
          await upsertDocSafe('schedules', safeId, cleanItem as unknown as Record<string, unknown>);
          if (isAdminUser && syncedTeacher) {
            await upsertDocSafe(
              'teachers',
              (syncedTeacher as Teacher).id,
              syncedTeacher as unknown as Record<string, unknown>
            );
          }
          if (isAdminUser && hasSettingsUpdate) {
            const settingsRef = doc(firestoreDb, 'settings', 'global');
            const settingsSnap = await getDoc(settingsRef);
            if (settingsSnap.exists()) {
              await updateDoc(settingsRef, {
                ...(nextYears ? { masterAcademicYears: nextYears } : {}),
                masterClasses: patchedSettings.masterClasses,
                masterSubjects: patchedSettings.masterSubjects,
                ...(patchedSettings.periodConfigs ? { periodConfigs: patchedSettings.periodConfigs } : {}),
                serverUpdatedAt: serverTimestamp(),
              });
            }
          }
          await persistAuditLogAsync(auditEntry);
          if (isAdminUser) {
            await syncStaffScopesToFirestore(nextDb);
          }
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(
            err,
            existsLocally ? OperationType.UPDATE : OperationType.CREATE,
            `schedules/${safeId}`
          );
        }
      });
    },
    [persistAuditLogAsync, pushSnapshotToServer, reportFirestoreError, syncStaffScopesToFirestore, trackSyncWrite]
  );

  const importSchedulesBatch = useCallback(
    (incoming: Omit<TeachingSchedule, 'id'>[]) => {
      const cur = dbRef.current;
      const roleScope = resolveUserRoleScope(cur);
      if (!roleScope.caps.canManageSchedules) {
        return 0;
      }
      const isAdminUser = roleScope.caps.isAdmin;
      const ops: BatchWriteOp[] = [];
      const created: TeachingSchedule[] = [];
      const fallbackYear = cur.session.academicYear || cur.settings.academicYear || createDefaultSettings().academicYear;
      const fallbackSem: SemesterType = cur.session.semester || cur.settings.semester || 'Ganjil';
      const defaultTeacherName = !isAdminUser
        ? roleScope.matchedTeacher?.name || cur.session.userName || ''
        : '';
      incoming.forEach((item, idx) => {
        if (!item.className.trim() || !item.subject.trim()) return;
        const id = `sch-${Date.now()}-${idx}-${Math.random().toString(36).slice(2, 6)}`;
        const record = normalizeSchedule(
          {
            ...item,
            id,
            teacherName: (item.teacherName || defaultTeacherName || '').trim(),
            academicYear: item.academicYear || fallbackYear,
            semester: item.semester === 'Genap' ? 'Genap' : item.semester === 'Ganjil' ? 'Ganjil' : fallbackSem,
          },
          idx,
          fallbackYear
        );
        if (!isAdminUser && !roleScope.isOwnSchedule(record)) return;
        created.push(record);
        ops.push({
          type: 'set',
          collectionName: 'schedules',
          docId: record.id,
          data: {
            ...record,
            serverCreatedAt: serverTimestamp(),
            serverUpdatedAt: serverTimestamp(),
          },
        });
      });

      if (ops.length === 0) return 0;

      const baseline = resolveBaselinePeriod(cur.settings);
      const updatedYears = isAdminUser
        ? addMissingAcademicYearsToMaster(
            cur.settings.masterAcademicYears,
            created.map((s) => s.academicYear)
          )
        : null;

      let workingSettings: SystemSettings = {
        ...cur.settings,
        ...(updatedYears ? { masterAcademicYears: updatedYears } : {}),
      };
      let hasMasterPeriodUpdate = Boolean(updatedYears);
      if (isAdminUser) {
        const byPeriod = new Map<string, { year: string; sem: SemesterType; classes: string[]; subjects: string[] }>();
        created.forEach((sch) => {
          const key = makePeriodKey(sch.academicYear, sch.semester);
          const bucket = byPeriod.get(key) || {
            year: sch.academicYear,
            sem: sch.semester,
            classes: [],
            subjects: [],
          };
          bucket.classes.push(sch.className);
          bucket.subjects.push(sch.subject);
          byPeriod.set(key, bucket);
        });
        byPeriod.forEach((bucket) => {
          const targetMaster = resolvePeriodMasterConfig(workingSettings, bucket.year, bucket.sem);
          const updatedClasses = addMissingClassesToMaster(targetMaster.masterClasses, bucket.classes);
          const updatedSubjects = addMissingSubjectsToMaster(targetMaster.masterSubjects, bucket.subjects);
          if (updatedClasses || updatedSubjects) {
            hasMasterPeriodUpdate = true;
            workingSettings = patchActivePeriodMasterFields(
              workingSettings,
              {
                ...(updatedClasses ? { masterClasses: updatedClasses } : {}),
                ...(updatedSubjects ? { masterSubjects: updatedSubjects } : {}),
              },
              bucket.year,
              bucket.sem
            );
          }
        });
      }

      const teacherMap = new Map<string, Teacher>();
      const nextTeachers = isAdminUser
        ? cur.teachers.map((t) => {
            let currentT = t;
            const tLower = t.name.trim().toLowerCase();
            if (!tLower) return t;
            let touched = false;
            created.forEach((sch) => {
              if (!doesRecordBelongToPeriod(currentT, sch.academicYear, sch.semester, baseline)) {
                return;
              }
              if (sch.teacherName.trim().toLowerCase() !== tLower) return;
              if (isNonTeachingSubjectLabel(sch.subject)) return;
              const res = assignClassToTeacherSubject(currentT, sch.subject, sch.className, true);
              if (res.changed) {
                currentT = normalizeTeacher(res.teacher);
                touched = true;
              }
            });
            if (touched) {
              teacherMap.set(currentT.id, currentT);
            }
            return currentT;
          })
        : cur.teachers;

      const patchedSettings = isAdminUser && hasMasterPeriodUpdate ? workingSettings : cur.settings;

      const baseNextDb: PortalDatabase = {
        ...cur,
        schedules: [...cur.schedules, ...created],
        teachers: nextTeachers,
        settings: patchedSettings,
      };
      const auditEntry = buildAuditLogEntry(cur, {
        action: 'import',
        entityType: 'schedule',
        entityId: 'batch',
        summary: `Mengimpor ${created.length} jadwal mengajar`,
        academicYear: fallbackYear,
        semester: fallbackSem,
      });
      const nextDb = appendAuditLogToDb(baseNextDb, auditEntry);
      setDb(nextDb);

      if (authModeRef.current === 'credentials') {
        void trackSyncWrite(() => pushSnapshotToServer(nextDb), false);
        return created.length;
      }

      void trackSyncWrite(async () => {
        try {
          if (isAdminUser) {
            teacherMap.forEach((t) => {
              ops.push({
                type: 'update',
                collectionName: 'teachers',
                docId: t.id,
                data: { ...t, serverUpdatedAt: serverTimestamp() },
              });
            });
            if (hasMasterPeriodUpdate) {
              const settingsSnap = await getDoc(doc(firestoreDb, 'settings', 'global'));
              if (settingsSnap.exists()) {
                ops.push({
                  type: 'update',
                  collectionName: 'settings',
                  docId: 'global',
                  data: {
                    ...(updatedYears ? { masterAcademicYears: updatedYears } : {}),
                    masterClasses: patchedSettings.masterClasses,
                    masterSubjects: patchedSettings.masterSubjects,
                    ...(patchedSettings.periodConfigs
                      ? { periodConfigs: patchedSettings.periodConfigs }
                      : {}),
                    serverUpdatedAt: serverTimestamp(),
                  },
                });
              }
            }
          }
          await commitBatchChunked(ops);
          await persistAuditLogAsync(auditEntry);
          if (isAdminUser) {
            await syncStaffScopesToFirestore(nextDb);
          }
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(err, OperationType.WRITE, 'schedules');
        }
      });
      return created.length;
    },
    [persistAuditLogAsync, pushSnapshotToServer, reportFirestoreError, syncStaffScopesToFirestore, trackSyncWrite]
  );

  const deleteSchedules = useCallback(
    (ids: string[]) => {
      if (ids.length === 0) return;
      const cur = dbRef.current;
      const roleScope = resolveUserRoleScope(cur);
      if (!roleScope.caps.canManageSchedules) {
        return;
      }
      const isAdminUser = roleScope.caps.isAdmin;
      const reqIdSet = new Set(ids);
      const allowedIds = cur.schedules
        .filter((s) => reqIdSet.has(s.id) && (isAdminUser || roleScope.isOwnSchedule(s)))
        .map((s) => s.id);
      if (allowedIds.length === 0) return;

      const idSet = new Set(allowedIds);
      const baseNextDb: PortalDatabase = {
        ...cur,
        schedules: cur.schedules.filter((s) => !idSet.has(s.id)),
      };
      const auditEntry = buildAuditLogEntry(cur, {
        action: 'delete',
        entityType: 'schedule',
        entityId: 'batch',
        summary: `Menghapus ${allowedIds.length} jadwal mengajar`,
      });
      const nextDb = appendAuditLogToDb(baseNextDb, auditEntry);
      setDb(nextDb);

      if (authModeRef.current === 'credentials') {
        void trackSyncWrite(() => pushSnapshotToServer(nextDb), false);
        return;
      }

      const ops: BatchWriteOp[] = allowedIds.map((id) => ({
        type: 'delete',
        collectionName: 'schedules',
        docId: id,
      }));
      void trackSyncWrite(async () => {
        try {
          await commitBatchChunked(ops);
          await persistAuditLogAsync(auditEntry);
          if (isAdminUser) {
            await syncStaffScopesToFirestore(nextDb);
          }
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(err, OperationType.DELETE, 'schedules');
        }
      });
    },
    [persistAuditLogAsync, pushSnapshotToServer, reportFirestoreError, syncStaffScopesToFirestore, trackSyncWrite]
  );

  const deleteSchedule = useCallback(
    (id: string) => {
      const cur = dbRef.current;
      const roleScope = resolveUserRoleScope(cur);
      if (!roleScope.caps.canManageSchedules) {
        return;
      }
      const isAdminUser = roleScope.caps.isAdmin;
      const target = cur.schedules.find((s) => s.id === id);
      if (!isAdminUser && (!target || !roleScope.isOwnSchedule(target))) return;
      const baseNextDb: PortalDatabase = {
        ...cur,
        schedules: cur.schedules.filter((s) => s.id !== id),
      };
      const auditEntry = buildAuditLogEntry(cur, {
        action: 'delete',
        entityType: 'schedule',
        entityId: id,
        summary: target
          ? `Menghapus jadwal ${target.className} • ${target.subject} (${target.day})`
          : `Menghapus jadwal mengajar (${id})`,
      });
      const nextDb = appendAuditLogToDb(baseNextDb, auditEntry);
      setDb(nextDb);

      if (authModeRef.current === 'credentials') {
        void trackSyncWrite(() => pushSnapshotToServer(nextDb), false);
        return;
      }

      void trackSyncWrite(async () => {
        try {
          await deleteDoc(doc(firestoreDb, 'schedules', id));
          await persistAuditLogAsync(auditEntry);
          if (isAdminUser) {
            await syncStaffScopesToFirestore(nextDb);
          }
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(err, OperationType.DELETE, `schedules/${id}`);
        }
      });
    },
    [persistAuditLogAsync, pushSnapshotToServer, reportFirestoreError, syncStaffScopesToFirestore, trackSyncWrite]
  );

  // Grades
  const upsertGradesBatch = useCallback(
    (entries: GradeEntry[]) => {
      if (entries.length === 0) return;
      const cur = dbRef.current;
      const roleScope = resolveUserRoleScope(cur);
      if (!roleScope.caps.canWriteGrades) {
        return;
      }
      const isAdminUser = roleScope.caps.isAdmin;
      const fallbackYear = cur.session.academicYear || cur.settings.academicYear || createDefaultSettings().academicYear;
      const fallbackSem: SemesterType = cur.session.semester || cur.settings.semester || 'Ganjil';
      const existingMap = new Map(cur.grades.map((g) => [g.id, g]));
      const sanitizedEntries = entries
        .map((entry, idx) => {
          const safeId = toFirestoreSafeId(entry.id);
          return normalizeGrade(
            {
              ...entry,
              id: safeId,
              academicYear: entry.academicYear || fallbackYear,
              semester: entry.semester === 'Genap' ? 'Genap' : entry.semester === 'Ganjil' ? 'Ganjil' : fallbackSem,
            },
            idx,
            fallbackYear
          );
        })
        .filter((entry) => {
          if (isAdminUser) return true;
          const existing = existingMap.get(entry.id);
          if (!roleScope.canWriteGradeFor(entry.className, entry.subject)) return false;
          if (existing && !roleScope.canWriteGradeFor(existing.className, existing.subject)) return false;
          return true;
        });

      if (sanitizedEntries.length === 0) return;

      const updatedYears = isAdminUser
        ? addMissingAcademicYearsToMaster(
            cur.settings.masterAcademicYears,
            sanitizedEntries.map((g) => g.academicYear)
          )
        : null;

      const map = new Map(cur.grades.map((g) => [g.id, g]));
      sanitizedEntries.forEach((entry) => map.set(entry.id, entry));
      const baseNextDb: PortalDatabase = {
        ...cur,
        grades: Array.from(map.values()),
        settings: updatedYears
          ? { ...cur.settings, masterAcademicYears: updatedYears }
          : cur.settings,
      };
      const firstGrade = sanitizedEntries[0];
      const auditEntry = buildAuditLogEntry(cur, {
        action: 'update',
        entityType: 'grade',
        entityId: 'batch',
        summary: `Menyimpan ${sanitizedEntries.length} nilai ${firstGrade.subject} (${firstGrade.examType}) kelas ${firstGrade.className}`,
        academicYear: firstGrade.academicYear,
        semester: firstGrade.semester,
      });
      const nextDb = appendAuditLogToDb(baseNextDb, auditEntry);
      setDb(nextDb);

      if (authModeRef.current === 'credentials') {
        void trackSyncWrite(() => pushSnapshotToServer(nextDb), false);
        return;
      }

      void trackSyncWrite(async () => {
        try {
          const existingSnap = await getDocs(collection(firestoreDb, 'grades'));
          const existingIds = new Set(existingSnap.docs.map((d) => d.id));
          const ops: BatchWriteOp[] = sanitizedEntries.map((cleanEntry) => {
            const isExisting = existingIds.has(cleanEntry.id);
            return {
              type: isExisting ? 'update' : 'set',
              collectionName: 'grades',
              docId: cleanEntry.id,
              data: isExisting
                ? { ...cleanEntry, serverUpdatedAt: serverTimestamp() }
                : {
                    ...cleanEntry,
                    serverCreatedAt: serverTimestamp(),
                    serverUpdatedAt: serverTimestamp(),
                  },
            };
          });
          if (updatedYears && isAdminUser) {
            const settingsSnap = await getDoc(doc(firestoreDb, 'settings', 'global'));
            if (settingsSnap.exists()) {
              ops.push({
                type: 'update',
                collectionName: 'settings',
                docId: 'global',
                data: {
                  masterAcademicYears: updatedYears,
                  serverUpdatedAt: serverTimestamp(),
                },
              });
            }
          }
          await commitBatchChunked(ops);
          await persistAuditLogAsync(auditEntry);
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(err, OperationType.WRITE, 'grades');
        }
      });
    },
    [persistAuditLogAsync, pushSnapshotToServer, reportFirestoreError, trackSyncWrite]
  );

  const deleteGradesForStudents = useCallback(
    (studentIds: string[], className: string, subject: string) => {
      const cur = dbRef.current;
      const roleScope = resolveUserRoleScope(cur);
      if (!roleScope.caps.canWriteGrades) {
        return;
      }
      if (!roleScope.caps.isAdmin && !roleScope.canWriteGradeFor(className, subject)) {
        return;
      }
      const stSet = new Set(studentIds);
      const { academicYear, semester } = cur.session;
      const toDelete = cur.grades.filter(
        (g) =>
          stSet.has(g.studentId) &&
          g.className === className &&
          g.subject === subject &&
          g.academicYear === academicYear &&
          g.semester === semester
      );
      if (toDelete.length === 0) return;

      const deleteIdSet = new Set(toDelete.map((g) => g.id));
      const baseNextDb: PortalDatabase = {
        ...cur,
        grades: cur.grades.filter((g) => !deleteIdSet.has(g.id)),
      };
      const auditEntry = buildAuditLogEntry(cur, {
        action: 'delete',
        entityType: 'grade',
        entityId: 'batch',
        summary: `Menghapus ${toDelete.length} nilai ${subject} kelas ${className}`,
        academicYear,
        semester,
      });
      const nextDb = appendAuditLogToDb(baseNextDb, auditEntry);
      setDb(nextDb);

      if (authModeRef.current === 'credentials') {
        void trackSyncWrite(() => pushSnapshotToServer(nextDb), false);
        return;
      }

      const ops: BatchWriteOp[] = toDelete.map((g) => ({
        type: 'delete',
        collectionName: 'grades',
        docId: g.id,
      }));
      void trackSyncWrite(async () => {
        try {
          await commitBatchChunked(ops);
          await persistAuditLogAsync(auditEntry);
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(err, OperationType.DELETE, 'grades');
        }
      });
    },
    [persistAuditLogAsync, pushSnapshotToServer, reportFirestoreError, trackSyncWrite]
  );

  const deleteGradesByIds = useCallback(
    (ids: string[]) => {
      if (ids.length === 0) return;
      const cur = dbRef.current;
      const roleScope = resolveUserRoleScope(cur);
      if (!roleScope.caps.canWriteGrades) {
        return;
      }
      const isAdminUser = roleScope.caps.isAdmin;
      const idSet = new Set(ids.map((id) => toFirestoreSafeId(id)));
      const existingToDelete = cur.grades.filter(
        (g) => idSet.has(g.id) && (isAdminUser || roleScope.canWriteGradeFor(g.className, g.subject))
      );
      if (existingToDelete.length === 0) return;

      const deleteSet = new Set(existingToDelete.map((g) => g.id));
      const baseNextDb: PortalDatabase = {
        ...cur,
        grades: cur.grades.filter((g) => !deleteSet.has(g.id)),
      };
      const auditEntry = buildAuditLogEntry(cur, {
        action: 'delete',
        entityType: 'grade',
        entityId: 'batch',
        summary: `Menghapus ${existingToDelete.length} entri nilai siswa`,
      });
      const nextDb = appendAuditLogToDb(baseNextDb, auditEntry);
      setDb(nextDb);

      if (authModeRef.current === 'credentials') {
        void trackSyncWrite(() => pushSnapshotToServer(nextDb), false);
        return;
      }

      const ops: BatchWriteOp[] = existingToDelete.map((g) => ({
        type: 'delete',
        collectionName: 'grades',
        docId: g.id,
      }));
      void trackSyncWrite(async () => {
        try {
          await commitBatchChunked(ops);
          await persistAuditLogAsync(auditEntry);
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(err, OperationType.DELETE, 'grades');
        }
      });
    },
    [persistAuditLogAsync, pushSnapshotToServer, reportFirestoreError, trackSyncWrite]
  );

  // Per-class custom Grade Matrices
  const upsertGradeMatrix = useCallback(
    (input: {
      id?: string;
      className: string;
      subject: string;
      examTypes: string[];
      academicYear?: string;
      semester?: SemesterType;
      ownerEmail?: string;
      ownerName?: string;
    }): GradeMatrixConfig | null => {
      const cur = dbRef.current;
      const roleScope = resolveUserRoleScope(cur);
      if (!roleScope.caps.canWriteGrades) return null;
      const isAdminUser = roleScope.caps.isAdmin;
      const cleanClass = clampStr(input.className.trim(), 64);
      const cleanSubject = clampStr(input.subject.trim(), 120);
      if (!cleanClass || !cleanSubject) return null;
      if (!isAdminUser && !roleScope.canWriteGradeFor(cleanClass, cleanSubject)) return null;

      const targetYear =
        (input.academicYear || cur.session.academicYear || cur.settings.academicYear).trim();
      const targetSem: SemesterType =
        input.semester === 'Genap'
          ? 'Genap'
          : input.semester === 'Ganjil'
          ? 'Ganjil'
          : cur.session.semester || cur.settings.semester || 'Ganjil';

      const sessionEmailLower = normalizeEmailId(cur.session.email) || DEFAULT_ADMIN_EMAIL;
      const requestedOwner =
        isAdminUser && input.ownerEmail && input.ownerEmail.includes('@')
          ? normalizeEmailId(input.ownerEmail)
          : sessionEmailLower;
      const resolvedOwnerEmail =
        requestedOwner && requestedOwner.includes('@') && requestedOwner.includes('.')
          ? requestedOwner
          : DEFAULT_ADMIN_EMAIL;
      const matchedOwnerAcc = cur.accounts.find(
        (a) => normalizeEmailId(a.email || a.id) === resolvedOwnerEmail
      );
      const resolvedOwnerName =
        (input.ownerName || '').trim() ||
        matchedOwnerAcc?.name ||
        (resolvedOwnerEmail === sessionEmailLower ? cur.session.userName : '') ||
        resolvedOwnerEmail;

      const matrixId = makeGradeMatrixId(
        targetYear,
        targetSem,
        cleanClass,
        cleanSubject,
        resolvedOwnerEmail
      );
      const existing = (cur.gradeMatrices || []).find((m) => m.id === matrixId);
      const existsLocally = Boolean(existing);

      const cleanConfig = normalizeGradeMatrix(
        {
          id: matrixId,
          className: cleanClass,
          subject: cleanSubject,
          ownerEmail: existing?.ownerEmail || resolvedOwnerEmail,
          ownerName: resolvedOwnerName,
          examTypes: input.examTypes,
          academicYear: targetYear,
          semester: targetSem,
          updatedAt: new Date().toISOString(),
        },
        0,
        targetYear,
        resolvedOwnerEmail,
        resolvedOwnerName
      );

      const currentMatrices = cur.gradeMatrices || [];
      const nextMatrices = existsLocally
        ? currentMatrices.map((m) => (m.id === cleanConfig.id ? cleanConfig : m))
        : [...currentMatrices, cleanConfig];

      const baseNextDb: PortalDatabase = {
        ...cur,
        gradeMatrices: nextMatrices,
      };
      const auditEntry = buildAuditLogEntry(cur, {
        action: existsLocally ? 'update' : 'create',
        entityType: 'grade',
        entityId: cleanConfig.id,
        summary: `${existsLocally ? 'Memperbarui' : 'Membuat'} struktur matriks ${cleanClass} • ${cleanSubject} (${cleanConfig.examTypes.length} kolom)`,
        academicYear: targetYear,
        semester: targetSem,
      });
      const nextDb = appendAuditLogToDb(baseNextDb, auditEntry);
      setDb(nextDb);

      if (authModeRef.current === 'credentials') {
        void trackSyncWrite(() => pushSnapshotToServer(nextDb), false);
        return cleanConfig;
      }

      void trackSyncWrite(async () => {
        try {
          await upsertDocSafe(
            'grade_matrices',
            cleanConfig.id,
            cleanConfig as unknown as Record<string, unknown>
          );
          await persistAuditLogAsync(auditEntry);
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(
            err,
            existsLocally ? OperationType.UPDATE : OperationType.CREATE,
            `grade_matrices/${cleanConfig.id}`
          );
        }
      });

      return cleanConfig;
    },
    [persistAuditLogAsync, pushSnapshotToServer, reportFirestoreError, trackSyncWrite]
  );

  const deleteGradeMatrix = useCallback(
    (matrixId: string) => {
      const cur = dbRef.current;
      const roleScope = resolveUserRoleScope(cur);
      if (!roleScope.caps.canWriteGrades) return;
      const isAdminUser = roleScope.caps.isAdmin;
      const target = (cur.gradeMatrices || []).find((m) => m.id === matrixId);
      if (!target) return;
      const sessionEmailLower = normalizeEmailId(cur.session.email);
      if (
        !isAdminUser &&
        (target.ownerEmail.trim().toLowerCase() !== sessionEmailLower ||
          !roleScope.canWriteGradeFor(target.className, target.subject))
      ) {
        return;
      }

      const baseNextDb: PortalDatabase = {
        ...cur,
        gradeMatrices: (cur.gradeMatrices || []).filter((m) => m.id !== matrixId),
      };
      const auditEntry = buildAuditLogEntry(cur, {
        action: 'delete',
        entityType: 'grade',
        entityId: matrixId,
        summary: `Mereset struktur matriks ${target.className} • ${target.subject} ke standar sekolah`,
        academicYear: target.academicYear,
        semester: target.semester,
      });
      const nextDb = appendAuditLogToDb(baseNextDb, auditEntry);
      setDb(nextDb);

      if (authModeRef.current === 'credentials') {
        void trackSyncWrite(() => pushSnapshotToServer(nextDb), false);
        return;
      }

      void trackSyncWrite(async () => {
        try {
          await deleteDoc(doc(firestoreDb, 'grade_matrices', matrixId));
          await persistAuditLogAsync(auditEntry);
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(err, OperationType.DELETE, `grade_matrices/${matrixId}`);
        }
      });
    },
    [persistAuditLogAsync, pushSnapshotToServer, reportFirestoreError, trackSyncWrite]
  );

  const renameGradeMatrixColumn = useCallback(
    (params: {
      className: string;
      subject: string;
      ownerEmail?: string;
      oldName: string;
      newName: string;
      examTypes: string[];
    }): boolean => {
      const cur = dbRef.current;
      const roleScope = resolveUserRoleScope(cur);
      if (!roleScope.caps.canWriteGrades) return false;
      const isAdminUser = roleScope.caps.isAdmin;
      const cleanClass = clampStr(params.className.trim(), 64);
      const cleanSubject = clampStr(params.subject.trim(), 120);
      const oldName = params.oldName.trim();
      const newName = clampStr(params.newName.trim(), 64);
      if (!cleanClass || !cleanSubject || !oldName || !newName || oldName === newName) {
        return false;
      }
      if (!isAdminUser && !roleScope.canWriteGradeFor(cleanClass, cleanSubject)) {
        return false;
      }

      const targetYear = (cur.session.academicYear || cur.settings.academicYear).trim();
      const targetSem: SemesterType =
        cur.session.semester || cur.settings.semester || 'Ganjil';
      const sessionEmailLower = normalizeEmailId(cur.session.email) || DEFAULT_ADMIN_EMAIL;
      const resolvedOwnerEmail =
        isAdminUser && params.ownerEmail && params.ownerEmail.includes('@')
          ? normalizeEmailId(params.ownerEmail)
          : sessionEmailLower;
      const validOwnerEmail =
        resolvedOwnerEmail && resolvedOwnerEmail.includes('@') && resolvedOwnerEmail.includes('.')
          ? resolvedOwnerEmail
          : DEFAULT_ADMIN_EMAIL;
      const matchedOwnerAcc = cur.accounts.find(
        (a) => normalizeEmailId(a.email || a.id) === validOwnerEmail
      );
      const resolvedOwnerName =
        matchedOwnerAcc?.name ||
        (validOwnerEmail === sessionEmailLower ? cur.session.userName : '') ||
        validOwnerEmail;

      const nextColsRaw = params.examTypes.map((c) => (c === oldName ? newName : c));
      const matrixId = makeGradeMatrixId(
        targetYear,
        targetSem,
        cleanClass,
        cleanSubject,
        validOwnerEmail
      );
      const existingMatrix = (cur.gradeMatrices || []).find((m) => m.id === matrixId);
      const cleanMatrix = normalizeGradeMatrix(
        {
          id: matrixId,
          className: cleanClass,
          subject: cleanSubject,
          ownerEmail: existingMatrix?.ownerEmail || validOwnerEmail,
          ownerName: resolvedOwnerName,
          examTypes: nextColsRaw,
          academicYear: targetYear,
          semester: targetSem,
          updatedAt: new Date().toISOString(),
        },
        0,
        targetYear,
        validOwnerEmail,
        resolvedOwnerName
      );

      const subjLower = cleanSubject.toLowerCase();
      const nowIso = new Date().toISOString();
      const oldGrades = cur.grades.filter(
        (g) =>
          g.academicYear === targetYear &&
          g.semester === targetSem &&
          g.className === cleanClass &&
          g.subject.trim().toLowerCase() === subjLower &&
          g.examType === oldName
      );

      const nextGradeMap = new Map(cur.grades.map((g) => [g.id, g]));
      const upsertedGrades: GradeEntry[] = [];
      const deletedGradeIds: string[] = [];

      oldGrades.forEach((oldEntry) => {
        const newId = makeGradeId(
          targetYear,
          targetSem,
          cleanClass,
          cleanSubject,
          newName,
          oldEntry.studentId
        );
        const existingTarget = nextGradeMap.get(newId);
        const migrated: GradeEntry = {
          ...oldEntry,
          id: newId,
          examType: newName,
          score: oldEntry.score !== null ? oldEntry.score : existingTarget?.score ?? null,
          note: oldEntry.note || existingTarget?.note || '',
          marker:
            oldEntry.marker !== 'neutral'
              ? oldEntry.marker
              : existingTarget?.marker || 'neutral',
          updatedAt: nowIso,
        };
        if (oldEntry.id !== newId) {
          nextGradeMap.delete(oldEntry.id);
          deletedGradeIds.push(oldEntry.id);
        }
        nextGradeMap.set(newId, migrated);
        upsertedGrades.push(migrated);
      });

      const currentMatrices = cur.gradeMatrices || [];
      const nextMatrices = existingMatrix
        ? currentMatrices.map((m) => (m.id === cleanMatrix.id ? cleanMatrix : m))
        : [...currentMatrices, cleanMatrix];

      const baseNextDb: PortalDatabase = {
        ...cur,
        gradeMatrices: nextMatrices,
        grades: Array.from(nextGradeMap.values()),
      };
      const auditEntry = buildAuditLogEntry(cur, {
        action: 'update',
        entityType: 'grade',
        entityId: cleanMatrix.id,
        summary: `Mengubah nama kolom matriks "${oldName}" -> "${newName}" (${cleanClass} • ${cleanSubject})`,
        academicYear: targetYear,
        semester: targetSem,
      });
      const nextDb = appendAuditLogToDb(baseNextDb, auditEntry);
      setDb(nextDb);

      if (authModeRef.current === 'credentials') {
        void trackSyncWrite(() => pushSnapshotToServer(nextDb), false);
        return true;
      }

      void trackSyncWrite(async () => {
        try {
          const ops: BatchWriteOp[] = [];
          const existingMtxSnap = await getDoc(doc(firestoreDb, 'grade_matrices', cleanMatrix.id));
          ops.push({
            type: existingMtxSnap.exists() ? 'update' : 'set',
            collectionName: 'grade_matrices',
            docId: cleanMatrix.id,
            data: existingMtxSnap.exists()
              ? { ...cleanMatrix, serverUpdatedAt: serverTimestamp() }
              : {
                  ...cleanMatrix,
                  serverCreatedAt: serverTimestamp(),
                  serverUpdatedAt: serverTimestamp(),
                },
          });

          if (upsertedGrades.length > 0) {
            const gradesSnap = await getDocs(collection(firestoreDb, 'grades'));
            const existingGradeIds = new Set(gradesSnap.docs.map((d) => d.id));
            upsertedGrades.forEach((g) => {
              const exists = existingGradeIds.has(g.id);
              ops.push({
                type: exists ? 'update' : 'set',
                collectionName: 'grades',
                docId: g.id,
                data: exists
                  ? { ...g, serverUpdatedAt: serverTimestamp() }
                  : { ...g, serverCreatedAt: serverTimestamp(), serverUpdatedAt: serverTimestamp() },
              });
            });
          }

          deletedGradeIds.forEach((gid) => {
            ops.push({
              type: 'delete',
              collectionName: 'grades',
              docId: gid,
            });
          });

          await commitBatchChunked(ops);
          await persistAuditLogAsync(auditEntry);
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(err, OperationType.WRITE, 'renameGradeMatrixColumn');
        }
      });

      return true;
    },
    [persistAuditLogAsync, pushSnapshotToServer, reportFirestoreError, trackSyncWrite]
  );

  const deleteGradeMatrixColumn = useCallback(
    (params: {
      className: string;
      subject: string;
      ownerEmail?: string;
      columnName: string;
      nextExamTypes: string[];
      deleteScores?: boolean;
    }): boolean => {
      const cur = dbRef.current;
      const roleScope = resolveUserRoleScope(cur);
      if (!roleScope.caps.canWriteGrades) return false;
      const isAdminUser = roleScope.caps.isAdmin;
      const cleanClass = clampStr(params.className.trim(), 64);
      const cleanSubject = clampStr(params.subject.trim(), 120);
      const columnName = params.columnName.trim();
      if (!cleanClass || !cleanSubject || !columnName || params.nextExamTypes.length === 0) {
        return false;
      }
      if (!isAdminUser && !roleScope.canWriteGradeFor(cleanClass, cleanSubject)) {
        return false;
      }

      const targetYear = (cur.session.academicYear || cur.settings.academicYear).trim();
      const targetSem: SemesterType =
        cur.session.semester || cur.settings.semester || 'Ganjil';
      const sessionEmailLower = normalizeEmailId(cur.session.email) || DEFAULT_ADMIN_EMAIL;
      const resolvedOwnerEmail =
        isAdminUser && params.ownerEmail && params.ownerEmail.includes('@')
          ? normalizeEmailId(params.ownerEmail)
          : sessionEmailLower;
      const validOwnerEmail =
        resolvedOwnerEmail && resolvedOwnerEmail.includes('@') && resolvedOwnerEmail.includes('.')
          ? resolvedOwnerEmail
          : DEFAULT_ADMIN_EMAIL;
      const matchedOwnerAcc = cur.accounts.find(
        (a) => normalizeEmailId(a.email || a.id) === validOwnerEmail
      );
      const resolvedOwnerName =
        matchedOwnerAcc?.name ||
        (validOwnerEmail === sessionEmailLower ? cur.session.userName : '') ||
        validOwnerEmail;

      const matrixId = makeGradeMatrixId(
        targetYear,
        targetSem,
        cleanClass,
        cleanSubject,
        validOwnerEmail
      );
      const existingMatrix = (cur.gradeMatrices || []).find((m) => m.id === matrixId);
      const cleanMatrix = normalizeGradeMatrix(
        {
          id: matrixId,
          className: cleanClass,
          subject: cleanSubject,
          ownerEmail: existingMatrix?.ownerEmail || validOwnerEmail,
          ownerName: resolvedOwnerName,
          examTypes: params.nextExamTypes,
          academicYear: targetYear,
          semester: targetSem,
          updatedAt: new Date().toISOString(),
        },
        0,
        targetYear,
        validOwnerEmail,
        resolvedOwnerName
      );

      const subjLower = cleanSubject.toLowerCase();
      const toDeleteIds = params.deleteScores
        ? cur.grades
            .filter(
              (g) =>
                g.academicYear === targetYear &&
                g.semester === targetSem &&
                g.className === cleanClass &&
                g.subject.trim().toLowerCase() === subjLower &&
                g.examType === columnName
            )
            .map((g) => g.id)
        : [];
      const delSet = new Set(toDeleteIds);

      const currentMatrices = cur.gradeMatrices || [];
      const nextMatrices = existingMatrix
        ? currentMatrices.map((m) => (m.id === cleanMatrix.id ? cleanMatrix : m))
        : [...currentMatrices, cleanMatrix];

      const baseNextDb: PortalDatabase = {
        ...cur,
        gradeMatrices: nextMatrices,
        grades: delSet.size > 0 ? cur.grades.filter((g) => !delSet.has(g.id)) : cur.grades,
      };
      const auditEntry = buildAuditLogEntry(cur, {
        action: 'update',
        entityType: 'grade',
        entityId: cleanMatrix.id,
        summary: `Menghapus kolom matriks "${columnName}" pada ${cleanClass} • ${cleanSubject}`,
        academicYear: targetYear,
        semester: targetSem,
      });
      const nextDb = appendAuditLogToDb(baseNextDb, auditEntry);
      setDb(nextDb);

      if (authModeRef.current === 'credentials') {
        void trackSyncWrite(() => pushSnapshotToServer(nextDb), false);
        return true;
      }

      void trackSyncWrite(async () => {
        try {
          const ops: BatchWriteOp[] = [];
          const existingMtxSnap = await getDoc(doc(firestoreDb, 'grade_matrices', cleanMatrix.id));
          ops.push({
            type: existingMtxSnap.exists() ? 'update' : 'set',
            collectionName: 'grade_matrices',
            docId: cleanMatrix.id,
            data: existingMtxSnap.exists()
              ? { ...cleanMatrix, serverUpdatedAt: serverTimestamp() }
              : {
                  ...cleanMatrix,
                  serverCreatedAt: serverTimestamp(),
                  serverUpdatedAt: serverTimestamp(),
                },
          });
          toDeleteIds.forEach((gid) => {
            ops.push({ type: 'delete', collectionName: 'grades', docId: gid });
          });
          await commitBatchChunked(ops);
          await persistAuditLogAsync(auditEntry);
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(err, OperationType.WRITE, 'deleteGradeMatrixColumn');
        }
      });

      return true;
    },
    [persistAuditLogAsync, pushSnapshotToServer, reportFirestoreError, trackSyncWrite]
  );

  const moveGradesSubject = useCallback(
    (params: {
      sourceSubject: string;
      targetSubject: string;
      classNames: string[];
      examTypes?: string[];
      studentIds?: string[];
      overwriteExisting?: boolean;
      deleteSource?: boolean;
    }): { movedCount: number; skippedConflict: number; deletedSourceCount: number } => {
      const cur = dbRef.current;
      const roleScope = resolveUserRoleScope(cur);
      if (!roleScope.caps.canWriteGrades) {
        return { movedCount: 0, skippedConflict: 0, deletedSourceCount: 0 };
      }
      const isAdminUser = roleScope.caps.isAdmin;
      const cleanSource = clampStr(params.sourceSubject.trim(), 120);
      const cleanTarget = clampStr(params.targetSubject.trim(), 120);
      if (
        !cleanSource ||
        !cleanTarget ||
        cleanSource.toLowerCase() === cleanTarget.toLowerCase()
      ) {
        return { movedCount: 0, skippedConflict: 0, deletedSourceCount: 0 };
      }

      const targetYear = (cur.session.academicYear || cur.settings.academicYear).trim();
      const targetSem: SemesterType =
        cur.session.semester || cur.settings.semester || 'Ganjil';
      const sourceLower = cleanSource.toLowerCase();
      const classSet = new Set(params.classNames);
      const examSet =
        params.examTypes && params.examTypes.length > 0 ? new Set(params.examTypes) : null;
      const studentSet =
        params.studentIds && params.studentIds.length > 0 ? new Set(params.studentIds) : null;
      const overwriteExisting = Boolean(params.overwriteExisting);
      const deleteSource = params.deleteSource !== false;

      const matchedEntries = cur.grades.filter((g) => {
        if (g.academicYear !== targetYear || g.semester !== targetSem) return false;
        if (g.subject.trim().toLowerCase() !== sourceLower) return false;
        if (classSet.size > 0 && !classSet.has(g.className)) return false;
        if (examSet && !examSet.has(g.examType)) return false;
        if (studentSet && !studentSet.has(g.studentId)) return false;
        if (g.score === null && !String(g.note || '').trim()) return false;
        if (
          !isAdminUser &&
          (!roleScope.canWriteGradeFor(g.className, g.subject) ||
            !roleScope.canWriteGradeFor(g.className, cleanTarget))
        ) {
          return false;
        }
        return true;
      });

      if (matchedEntries.length === 0) {
        return { movedCount: 0, skippedConflict: 0, deletedSourceCount: 0 };
      }

      const nowIso = new Date().toISOString();
      const nextGradeMap = new Map(cur.grades.map((g) => [g.id, g]));
      const upsertedGrades: GradeEntry[] = [];
      const deletedGradeIds: string[] = [];
      let skippedConflict = 0;

      const movedExamsByClass = new Map<string, Set<string>>();

      matchedEntries.forEach((oldEntry) => {
        const newId = toFirestoreSafeId(
          makeGradeId(
            targetYear,
            targetSem,
            oldEntry.className,
            cleanTarget,
            oldEntry.examType,
            oldEntry.studentId
          )
        );
        const existingTarget = nextGradeMap.get(newId);
        const hasExistingContent = Boolean(
          existingTarget && (existingTarget.score !== null || String(existingTarget.note || '').trim())
        );

        if (hasExistingContent && !overwriteExisting) {
          skippedConflict += 1;
          return;
        }

        const migrated: GradeEntry = normalizeGrade(
          {
            ...oldEntry,
            id: newId,
            subject: cleanTarget,
            academicYear: targetYear,
            semester: targetSem,
            updatedAt: nowIso,
          },
          0,
          targetYear
        );

        nextGradeMap.set(newId, migrated);
        upsertedGrades.push(migrated);

        if (!isDailyGradeExamType(oldEntry.examType)) {
          if (!movedExamsByClass.has(oldEntry.className)) {
            movedExamsByClass.set(oldEntry.className, new Set());
          }
          movedExamsByClass.get(oldEntry.className)!.add(oldEntry.examType);
        }

        if (deleteSource && oldEntry.id !== newId) {
          nextGradeMap.delete(oldEntry.id);
          deletedGradeIds.push(oldEntry.id);
        }
      });

      if (upsertedGrades.length === 0) {
        return { movedCount: 0, skippedConflict, deletedSourceCount: 0 };
      }

      // If targetSubject already has a custom matrix for a class, ensure moved non-daily examTypes are visible there
      const targetLower = cleanTarget.toLowerCase();
      const updatedMatrices: GradeMatrixConfig[] = [];
      const nextMatricesList = (cur.gradeMatrices || []).map((m) => {
        if (
          m.academicYear !== targetYear ||
          m.semester !== targetSem ||
          m.subject.trim().toLowerCase() !== targetLower
        ) {
          return m;
        }
        const movedExams = movedExamsByClass.get(m.className);
        if (!movedExams || movedExams.size === 0) return m;
        const missing = Array.from(movedExams).filter(
          (ex) => !m.examTypes.some((c) => c.toLowerCase() === ex.toLowerCase())
        );
        if (missing.length === 0) return m;
        const updated = {
          ...m,
          examTypes: [...m.examTypes, ...missing],
          updatedAt: nowIso,
        };
        updatedMatrices.push(updated);
        return updated;
      });

      const movedClassesSummary = Array.from(
        new Set(upsertedGrades.map((g) => g.className))
      )
        .sort(compareClassNames)
        .join(', ');

      const baseNextDb: PortalDatabase = {
        ...cur,
        grades: Array.from(nextGradeMap.values()),
        gradeMatrices: nextMatricesList,
      };
      const auditEntry = buildAuditLogEntry(cur, {
        action: 'update',
        entityType: 'grade',
        entityId: 'move-subject',
        summary: `${deleteSource ? 'Memindahkan' : 'Menyalin'} ${upsertedGrades.length} nilai dari "${cleanSource}" ke "${cleanTarget}" (${movedClassesSummary})`,
        academicYear: targetYear,
        semester: targetSem,
      });
      const nextDb = appendAuditLogToDb(baseNextDb, auditEntry);
      setDb(nextDb);

      if (authModeRef.current === 'credentials') {
        void trackSyncWrite(() => pushSnapshotToServer(nextDb), false);
        return {
          movedCount: upsertedGrades.length,
          skippedConflict,
          deletedSourceCount: deletedGradeIds.length,
        };
      }

      void trackSyncWrite(async () => {
        try {
          const ops: BatchWriteOp[] = [];
          const gradesSnap = await getDocs(collection(firestoreDb, 'grades'));
          const existingGradeIds = new Set(gradesSnap.docs.map((d) => d.id));
          upsertedGrades.forEach((g) => {
            const exists = existingGradeIds.has(g.id);
            ops.push({
              type: exists ? 'update' : 'set',
              collectionName: 'grades',
              docId: g.id,
              data: exists
                ? { ...g, serverUpdatedAt: serverTimestamp() }
                : {
                    ...g,
                    serverCreatedAt: serverTimestamp(),
                    serverUpdatedAt: serverTimestamp(),
                  },
            });
          });
          deletedGradeIds.forEach((gid) => {
            ops.push({ type: 'delete', collectionName: 'grades', docId: gid });
          });
          updatedMatrices.forEach((m) => {
            ops.push({
              type: 'update',
              collectionName: 'grade_matrices',
              docId: m.id,
              data: {
                examTypes: m.examTypes,
                updatedAt: m.updatedAt,
                serverUpdatedAt: serverTimestamp(),
              },
            });
          });
          await commitBatchChunked(ops);
          await persistAuditLogAsync(auditEntry);
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(err, OperationType.WRITE, 'moveGradesSubject');
        }
      });

      return {
        movedCount: upsertedGrades.length,
        skippedConflict,
        deletedSourceCount: deletedGradeIds.length,
      };
    },
    [persistAuditLogAsync, pushSnapshotToServer, reportFirestoreError, trackSyncWrite]
  );

  // Students
  const upsertStudent = useCallback(
    (student: Student) => {
      const cur = dbRef.current;
      const roleScope = resolveUserRoleScope(cur);
      if (!roleScope.caps.canEditStudents) {
        return;
      }
      const isAdminUser = roleScope.caps.isAdmin;
      const activeYear = (cur.session.academicYear || cur.settings.academicYear).trim();
      const activeSem: SemesterType = cur.session.semester === 'Genap' ? 'Genap' : 'Ganjil';
      const existingMatch = cur.students.find((s) => s.id === toFirestoreSafeId(student.id));
      const existsLocally = Boolean(existingMatch);

      if (!isAdminUser) {
        if (!existsLocally || !existingMatch) return;
        if (!roleScope.canEditStudentRecord(existingMatch)) return;
      }

      const targetYear = (existingMatch?.academicYear || student.academicYear || activeYear).trim();
      const targetSem: SemesterType =
        existingMatch?.semester || student.semester || activeSem;
      const safeId = existsLocally
        ? existingMatch!.id
        : makePeriodScopedId('st', targetYear, targetSem, student.id);
      const cleanStudent = normalizeStudent(
        !isAdminUser && existingMatch
          ? {
              ...student,
              id: safeId,
              nis: existingMatch.nis,
              nisn: existingMatch.nisn,
              className: existingMatch.className,
              homeroomTeacher: existingMatch.homeroomTeacher,
              counselorTeacher: existingMatch.counselorTeacher,
              academicYear: existingMatch.academicYear,
              semester: existingMatch.semester,
            }
          : {
              ...student,
              id: safeId,
              academicYear: student.academicYear || targetYear,
              semester: student.semester || targetSem,
            }
      );

      const periodCfg = resolvePeriodMasterConfig(cur.settings, targetYear, targetSem);
      const needsClassAdd =
        isAdminUser &&
        Boolean(cleanStudent.className) &&
        !periodCfg.masterClasses.includes(cleanStudent.className);
      const nextPeriodClasses = needsClassAdd
        ? [...periodCfg.masterClasses, cleanStudent.className].slice(0, 100)
        : periodCfg.masterClasses;
      const nextSettings = needsClassAdd
        ? patchActivePeriodMasterFields(
            cur.settings,
            { masterClasses: nextPeriodClasses },
            targetYear,
            targetSem
          )
        : cur.settings;

      const baseNextDb: PortalDatabase = {
        ...cur,
        students: existsLocally
          ? cur.students.map((s) => (s.id === safeId ? cleanStudent : s))
          : [...cur.students, cleanStudent],
        settings: nextSettings,
      };
      const auditEntry = buildAuditLogEntry(cur, {
        action: existsLocally ? 'update' : 'create',
        entityType: 'student',
        entityId: safeId,
        summary: `${existsLocally ? 'Memperbarui' : 'Menambah'} siswa ${cleanStudent.name} (${cleanStudent.className})`,
        academicYear: targetYear,
        semester: targetSem,
      });
      const nextDb = appendAuditLogToDb(baseNextDb, auditEntry);
      setDb(nextDb);

      if (authModeRef.current === 'credentials') {
        void trackSyncWrite(() => pushSnapshotToServer(nextDb), false);
        return;
      }

      void trackSyncWrite(async () => {
        try {
          const studentSnap = await getDoc(doc(firestoreDb, 'students', safeId));
          const ops: BatchWriteOp[] = [
            {
              type: studentSnap.exists() ? 'update' : 'set',
              collectionName: 'students',
              docId: safeId,
              data: studentSnap.exists()
                ? { ...cleanStudent, serverUpdatedAt: serverTimestamp() }
                : {
                    ...cleanStudent,
                    serverCreatedAt: serverTimestamp(),
                    serverUpdatedAt: serverTimestamp(),
                  },
            },
          ];
          if (needsClassAdd && isAdminUser) {
            const settingsSnap = await getDoc(doc(firestoreDb, 'settings', 'global'));
            if (settingsSnap.exists()) {
              ops.push({
                type: 'update',
                collectionName: 'settings',
                docId: 'global',
                data: {
                  masterClasses: nextSettings.masterClasses,
                  periodConfigs: nextSettings.periodConfigs,
                  serverUpdatedAt: serverTimestamp(),
                },
              });
            }
          }
          await commitBatchChunked(ops);
          await persistAuditLogAsync(auditEntry);
          if (isAdminUser) {
            await syncStaffScopesToFirestore(nextDb);
          }
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(
            err,
            existsLocally ? OperationType.UPDATE : OperationType.CREATE,
            `students/${safeId}`
          );
        }
      });
    },
    [persistAuditLogAsync, pushSnapshotToServer, reportFirestoreError, syncStaffScopesToFirestore, trackSyncWrite]
  );

  const importStudentsBatch = useCallback(
    (incoming: Omit<Student, 'id'>[]) => {
      const cur = dbRef.current;
      if (!isSessionAdmin(cur.session)) {
        return { added: 0, updated: 0 };
      }
      const activeYear = (cur.session.academicYear || cur.settings.academicYear).trim();
      const activeSem: SemesterType = cur.session.semester === 'Genap' ? 'Genap' : 'Ganjil';
      const baseline = resolveBaselinePeriod(cur.settings);
      const periodCfg = resolvePeriodMasterConfig(cur.settings, activeYear, activeSem);

      let added = 0;
      let updated = 0;
      const nextStudents = [...cur.students];
      const newClasses = new Set(periodCfg.masterClasses);
      const recordsToSave: Student[] = [];

      incoming.forEach((item, index) => {
        const cleanNis = item.nis.trim();
        const cleanName = item.name.trim();
        const cleanClass = item.className.trim();
        if (!cleanName || !cleanClass) return;

        newClasses.add(cleanClass);
        const existingIdx = cleanNis
          ? nextStudents.findIndex(
              (s) =>
                doesRecordBelongToPeriod(s, activeYear, activeSem, baseline) &&
                s.nis.toLowerCase() === cleanNis.toLowerCase()
            )
          : -1;

        if (existingIdx >= 0) {
          const prevStudent = nextStudents[existingIdx];
          const updatedStudent = normalizeStudent(
            {
              ...prevStudent,
              ...item,
              nis: cleanNis,
              name: cleanName,
              className: cleanClass,
              photo: item.photo || prevStudent.photo,
              academicYear: activeYear,
              semester: activeSem,
            },
            index
          );
          nextStudents[existingIdx] = updatedStudent;
          recordsToSave.push(updatedStudent);
          updated += 1;
        } else {
          const id = makePeriodScopedId(
            'st',
            activeYear,
            activeSem,
            `st-${Date.now()}-${index}-${Math.random().toString(36).slice(2, 6)}`
          );
          const newStudent = normalizeStudent(
            {
              ...item,
              id,
              nis: cleanNis || `${Date.now().toString().slice(-4)}${index}`,
              name: cleanName,
              className: cleanClass,
              academicYear: activeYear,
              semester: activeSem,
            },
            index
          );
          nextStudents.push(newStudent);
          recordsToSave.push(newStudent);
          added += 1;
        }
      });

      if (recordsToSave.length === 0) return { added: 0, updated: 0 };

      const masterClasses = Array.from(newClasses).slice(0, 100);
      const nextSettings = patchActivePeriodMasterFields(
        cur.settings,
        { masterClasses },
        activeYear,
        activeSem
      );

      const baseNextDb: PortalDatabase = {
        ...cur,
        students: nextStudents,
        settings: nextSettings,
      };
      const auditEntry = buildAuditLogEntry(cur, {
        action: 'import',
        entityType: 'student',
        entityId: 'batch',
        summary: `Mengimpor data siswa (${added} baru, ${updated} diperbarui)`,
        academicYear: activeYear,
        semester: activeSem,
      });
      const nextDb = appendAuditLogToDb(baseNextDb, auditEntry);
      setDb(nextDb);

      if (authModeRef.current === 'credentials') {
        void trackSyncWrite(() => pushSnapshotToServer(nextDb), false);
        return { added, updated };
      }

      void trackSyncWrite(async () => {
        try {
          const existingSnap = await getDocs(collection(firestoreDb, 'students'));
          const existingIds = new Set(existingSnap.docs.map((d) => d.id));
          const ops: BatchWriteOp[] = recordsToSave.map((rec) => {
            const existsInDb = existingIds.has(rec.id);
            return {
              type: existsInDb ? 'update' : 'set',
              collectionName: 'students',
              docId: rec.id,
              data: existsInDb
                ? { ...rec, serverUpdatedAt: serverTimestamp() }
                : {
                    ...rec,
                    serverCreatedAt: serverTimestamp(),
                    serverUpdatedAt: serverTimestamp(),
                  },
            };
          });
          const settingsSnap = await getDoc(doc(firestoreDb, 'settings', 'global'));
          if (settingsSnap.exists()) {
            ops.push({
              type: 'update',
              collectionName: 'settings',
              docId: 'global',
              data: {
                masterClasses: nextSettings.masterClasses,
                periodConfigs: nextSettings.periodConfigs,
                serverUpdatedAt: serverTimestamp(),
              },
            });
          }
          await commitBatchChunked(ops);
          await persistAuditLogAsync(auditEntry);
          await syncStaffScopesToFirestore(nextDb);
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(err, OperationType.WRITE, 'students');
        }
      });

      return { added, updated };
    },
    [persistAuditLogAsync, pushSnapshotToServer, reportFirestoreError, syncStaffScopesToFirestore, trackSyncWrite]
  );

  const deleteStudent = useCallback(
    (studentId: string) => {
      const cur = dbRef.current;
      if (!isSessionAdmin(cur.session)) return;
      const targetStudent = cur.students.find((s) => s.id === studentId);
      const baseline = resolveBaselinePeriod(cur.settings);
      const targetYear = (targetStudent?.academicYear || baseline.academicYear).trim();
      const targetSem: SemesterType = targetStudent?.academicYear
        ? targetStudent.semester === 'Genap'
          ? 'Genap'
          : 'Ganjil'
        : baseline.semester;
      const relatedGrades = cur.grades.filter((g) => g.studentId === studentId);
      const targetCfg = resolvePeriodMasterConfig(cur.settings, targetYear, targetSem);
      const curSpecial = targetCfg.specialClassMemberships || {};
      let specialChanged = false;
      const nextSpecial: Record<string, string[]> = {};
      Object.entries(curSpecial).forEach(([cls, ids]) => {
        const filtered = ids.filter((id) => id !== studentId);
        if (filtered.length !== ids.length) specialChanged = true;
        nextSpecial[cls] = filtered;
      });
      const nextSettings = specialChanged
        ? patchActivePeriodMasterFields(
            cur.settings,
            { specialClassMemberships: nextSpecial },
            targetYear,
            targetSem
          )
        : cur.settings;

      const baseNextDb: PortalDatabase = {
        ...cur,
        students: cur.students.filter((s) => s.id !== studentId),
        grades: cur.grades.filter((g) => g.studentId !== studentId),
        settings: nextSettings,
      };
      const auditEntry = buildAuditLogEntry(cur, {
        action: 'delete',
        entityType: 'student',
        entityId: studentId,
        summary: `Menghapus siswa ${targetStudent?.name || studentId}`,
        academicYear: targetYear,
        semester: targetSem,
      });
      const nextDb = appendAuditLogToDb(baseNextDb, auditEntry);
      setDb(nextDb);

      if (authModeRef.current === 'credentials') {
        void trackSyncWrite(() => pushSnapshotToServer(nextDb), false);
        return;
      }

      const ops: BatchWriteOp[] = [
        { type: 'delete', collectionName: 'students', docId: studentId },
        ...relatedGrades.map((g) => ({
          type: 'delete' as const,
          collectionName: 'grades',
          docId: g.id,
        })),
        ...(specialChanged
          ? [
              {
                type: 'update' as const,
                collectionName: 'settings',
                docId: 'global',
                data: {
                  specialClassMemberships: nextSettings.specialClassMemberships,
                  periodConfigs: nextSettings.periodConfigs,
                  serverUpdatedAt: serverTimestamp(),
                },
              },
            ]
          : []),
      ];
      void trackSyncWrite(async () => {
        try {
          await commitBatchChunked(ops);
          await persistAuditLogAsync(auditEntry);
          await syncStaffScopesToFirestore(nextDb);
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(err, OperationType.DELETE, `students/${studentId}`);
        }
      });
    },
    [persistAuditLogAsync, pushSnapshotToServer, reportFirestoreError, syncStaffScopesToFirestore, trackSyncWrite]
  );

  const deleteStudentsBatch = useCallback(
    (ids: string[]) => {
      if (ids.length === 0) return;
      const cur = dbRef.current;
      if (!isSessionAdmin(cur.session)) return;
      const idSet = new Set(ids);
      const relatedGrades = cur.grades.filter((g) => idSet.has(g.studentId));
      const activeYear = (cur.session.academicYear || cur.settings.academicYear).trim();
      const activeSem: SemesterType = cur.session.semester === 'Genap' ? 'Genap' : 'Ganjil';
      const activeCfg = resolvePeriodMasterConfig(cur.settings, activeYear, activeSem);
      const curSpecial = activeCfg.specialClassMemberships || {};
      let specialChanged = false;
      const nextSpecial: Record<string, string[]> = {};
      Object.entries(curSpecial).forEach(([cls, memberIds]) => {
        const filtered = memberIds.filter((id) => !idSet.has(id));
        if (filtered.length !== memberIds.length) specialChanged = true;
        nextSpecial[cls] = filtered;
      });
      const nextSettings = specialChanged
        ? patchActivePeriodMasterFields(
            cur.settings,
            { specialClassMemberships: nextSpecial },
            activeYear,
            activeSem
          )
        : cur.settings;

      const baseNextDb: PortalDatabase = {
        ...cur,
        students: cur.students.filter((s) => !idSet.has(s.id)),
        grades: cur.grades.filter((g) => !idSet.has(g.studentId)),
        settings: nextSettings,
      };
      const auditEntry = buildAuditLogEntry(cur, {
        action: 'delete',
        entityType: 'student',
        entityId: 'batch',
        summary: `Menghapus massal ${ids.length} data siswa`,
        academicYear: activeYear,
        semester: activeSem,
      });
      const nextDb = appendAuditLogToDb(baseNextDb, auditEntry);
      setDb(nextDb);

      if (authModeRef.current === 'credentials') {
        void trackSyncWrite(() => pushSnapshotToServer(nextDb), false);
        return;
      }

      const ops: BatchWriteOp[] = [
        ...ids.map((id) => ({
          type: 'delete' as const,
          collectionName: 'students',
          docId: id,
        })),
        ...relatedGrades.map((g) => ({
          type: 'delete' as const,
          collectionName: 'grades',
          docId: g.id,
        })),
        ...(specialChanged
          ? [
              {
                type: 'update' as const,
                collectionName: 'settings',
                docId: 'global',
                data: {
                  specialClassMemberships: nextSettings.specialClassMemberships,
                  periodConfigs: nextSettings.periodConfigs,
                  serverUpdatedAt: serverTimestamp(),
                },
              },
            ]
          : []),
      ];
      void trackSyncWrite(async () => {
        try {
          await commitBatchChunked(ops);
          await persistAuditLogAsync(auditEntry);
          await syncStaffScopesToFirestore(nextDb);
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(err, OperationType.DELETE, 'students');
        }
      });
    },
    [persistAuditLogAsync, pushSnapshotToServer, reportFirestoreError, syncStaffScopesToFirestore, trackSyncWrite]
  );

  // Teachers (optionally creates/updates linked login account + credentials atomically)
  const upsertTeacher = useCallback(
    async (
      teacher: Teacher,
      accountInput?: TeacherAccountSyncInput
    ): Promise<{ ok: boolean; error?: string }> => {
      const cur = dbRef.current;
      if (!isSessionAdmin(cur.session)) {
        return { ok: false, error: 'Hanya Admin yang dapat mengelola data guru dan akun.' };
      }

      const oldTeacherSnapshot = cur.teachers.find((t) => t.id === toFirestoreSafeId(teacher.id));
      let accountSyncPlan: {
        emailLower: string;
        previousAccountId?: string;
        existingAccount?: UserAccount;
        resolvedUsername: string;
        resolvedHasPassword: boolean;
        resolvedRole: AccountRole;
        resolvedAccountStatus: 'Aktif' | 'Nonaktif';
        syncedCredentialRecord: CredentialSyncRecord | null;
      } | null = null;

      if (accountInput?.enabled) {
        const cleanUsername = (accountInput.username || '').trim().toLowerCase();
        const rawPassword = typeof accountInput.password === 'string' ? accountInput.password : '';
        const rawEmailLower = normalizeEmailId(accountInput.email ?? teacher.email ?? '');

        let existingAccount: UserAccount | undefined;
        if (accountInput.previousAccountId) {
          const prevKey = normalizeEmailId(accountInput.previousAccountId);
          existingAccount = cur.accounts.find(
            (a) => normalizeEmailId(a.id) === prevKey || normalizeEmailId(a.email) === prevKey
          );
        }
        if (!existingAccount && rawEmailLower) {
          existingAccount = cur.accounts.find(
            (a) => normalizeEmailId(a.email || a.id) === rawEmailLower
          );
        }
        if (!existingAccount) {
          const matchIdx = findMatchingAccountIndexForTeacher(
            cur.accounts,
            oldTeacherSnapshot || teacher
          );
          if (matchIdx >= 0) existingAccount = cur.accounts[matchIdx];
        }

        const existingAccEmail = existingAccount
          ? normalizeEmailId(existingAccount.email || existingAccount.id)
          : '';

        if (!rawEmailLower && !cleanUsername && !existingAccEmail) {
          return {
            ok: false,
            error: 'Isi Username Login atau Email Google untuk membuat akun guru.',
          };
        }

        if (cleanUsername && !/^[a-z0-9._-]{3,40}$/.test(cleanUsername)) {
          return {
            ok: false,
            error:
              'Username harus 3–40 karakter (huruf kecil, angka, titik, garis bawah, atau tanda hubung).',
          };
        }

        const emailLower =
          existingAccEmail === DEFAULT_ADMIN_EMAIL
            ? DEFAULT_ADMIN_EMAIL
            : rawEmailLower ||
              (existingAccEmail && !existingAccEmail.endsWith('@akun.portal')
                ? existingAccEmail
                : cleanUsername
                  ? `${cleanUsername}@akun.portal`
                  : existingAccEmail);

        if (!emailLower || !/^[^@]+@[^@]+\.[^@]+$/.test(emailLower)) {
          return { ok: false, error: 'Alamat Email akun tidak valid.' };
        }

        if (rawPassword && rawPassword.length < 6) {
          return { ok: false, error: 'Password minimal 6 karakter.' };
        }

        if (!rawEmailLower && !existingAccount?.hasPassword && !rawPassword) {
          return {
            ok: false,
            error: 'Password minimal 6 karakter wajib diisi jika akun dibuat tanpa Email Google.',
          };
        }

        if (cleanUsername && !existingAccount?.hasPassword && !rawPassword) {
          return {
            ok: false,
            error: 'Isi password (min. 6 karakter) untuk mengaktifkan login dengan username.',
          };
        }

        const duplicateEmail = cur.accounts.find(
          (a) =>
            normalizeEmailId(a.email || a.id) === emailLower &&
            a.id !== existingAccount?.id
        );
        if (duplicateEmail) {
          return {
            ok: false,
            error: `Email "${emailLower}" sudah digunakan oleh akun lain (${duplicateEmail.name}).`,
          };
        }

        if (cleanUsername) {
          const duplicateUser = cur.accounts.find(
            (a) =>
              (a.username || '').trim().toLowerCase() === cleanUsername &&
              a.id !== existingAccount?.id
          );
          if (duplicateUser) {
            return {
              ok: false,
              error: `Username "${cleanUsername}" sudah digunakan oleh akun lain (${duplicateUser.name}).`,
            };
          }
        }

        const isProtectedBootstrap =
          emailLower === DEFAULT_ADMIN_EMAIL || existingAccEmail === DEFAULT_ADMIN_EMAIL;
        const resolvedRole: AccountRole = isProtectedBootstrap
          ? 'Admin'
          : accountInput.role ||
            existingAccount?.role ||
            mapPositionToAccountRole(teacher.position) ||
            'Guru Mapel';
        const resolvedAccountStatus: 'Aktif' | 'Nonaktif' = isProtectedBootstrap
          ? 'Aktif'
          : accountInput.status ||
            (teacher.status === 'Nonaktif' ? 'Nonaktif' : 'Aktif');

        let resolvedUsername = cleanUsername || existingAccount?.username || '';
        let resolvedHasPassword = Boolean(rawPassword || existingAccount?.hasPassword);
        let syncedCredentialRecord: CredentialSyncRecord | null = null;

        if (resolvedUsername || rawPassword) {
          try {
            if (
              authModeRef.current === 'google' &&
              auth.currentUser &&
              (serverCredentialsCountRef.current === null ||
                serverCredentialsCountRef.current === 0)
            ) {
              await syncAdminCredentialsWithCloud(auth.currentUser);
            }
            const token = await getActiveBearerToken();
            if (!token) {
              return {
                ok: false,
                error: 'Sesi login tidak ditemukan untuk menyimpan kredensial username/password.',
              };
            }
            const prevIdForServer =
              existingAccount && existingAccount.id !== emailLower
                ? existingAccount.id
                : undefined;
            const res = await fetch('/api/accounts/credentials', {
              method: 'POST',
              headers: {
                'Content-Type': 'application/json',
                Authorization: `Bearer ${token}`,
              },
              body: JSON.stringify({
                accountId: emailLower,
                previousId: prevIdForServer,
                username: resolvedUsername,
                password: rawPassword,
                email: emailLower,
                name: teacher.name.trim(),
                role: resolvedRole,
                nip: teacher.nip.trim(),
                status: resolvedAccountStatus,
                signatureImage: existingAccount?.signatureImage || '',
                schoolStampImage:
                  resolvedRole === 'Kepala Sekolah'
                    ? existingAccount?.schoolStampImage || ''
                    : '',
              }),
            });
            const json = (await res.json()) as {
              ok?: boolean;
              error?: string;
              meta?: { username: string; hasPassword: boolean };
              credentialRecord?: CredentialSyncRecord;
            };
            if (!res.ok || !json.ok) {
              return {
                ok: false,
                error: json.error || 'Gagal menyimpan kredensial username/password.',
              };
            }
            if (json.meta) {
              resolvedUsername = json.meta.username;
              resolvedHasPassword =
                Boolean(json.meta.hasPassword) ||
                (!rawPassword && Boolean(resolvedUsername) && Boolean(existingAccount?.hasPassword));
              if (prevIdForServer && prevIdForServer !== emailLower) {
                delete credentialsMetaRef.current[prevIdForServer];
              }
              credentialsMetaRef.current[emailLower] = {
                username: resolvedUsername,
                hasPassword: resolvedHasPassword,
              };
              if (json.meta.hasPassword && resolvedUsername) {
                setServerHasCredentials(true);
                serverCredentialsCountRef.current = Math.max(
                  serverCredentialsCountRef.current || 0,
                  1
                );
              }
            }
            if (
              json.credentialRecord &&
              json.credentialRecord.passwordHash &&
              json.credentialRecord.salt
            ) {
              syncedCredentialRecord = json.credentialRecord;
            }
          } catch {
            return {
              ok: false,
              error: 'Gagal terhubung ke server untuk menyimpan kredensial login.',
            };
          }
        }

        accountSyncPlan = {
          emailLower,
          previousAccountId:
            existingAccount && existingAccount.id !== emailLower
              ? existingAccount.id
              : undefined,
          existingAccount,
          resolvedUsername,
          resolvedHasPassword,
          resolvedRole,
          resolvedAccountStatus,
          syncedCredentialRecord,
        };
      }

      const latestCur = dbRef.current;
      const activeYear = (latestCur.session.academicYear || latestCur.settings.academicYear).trim();
      const activeSem: SemesterType = latestCur.session.semester === 'Genap' ? 'Genap' : 'Ganjil';
      const baseline = resolveBaselinePeriod(latestCur.settings);
      const oldTeacher = latestCur.teachers.find((t) => t.id === toFirestoreSafeId(teacher.id));
      const existsLocally = Boolean(oldTeacher);
      const targetYear = (teacher.academicYear || oldTeacher?.academicYear || activeYear).trim();
      const targetSem: SemesterType =
        teacher.semester || oldTeacher?.semester || activeSem;
      const safeId = existsLocally
        ? oldTeacher!.id
        : makePeriodScopedId('tch', targetYear, targetSem, teacher.id);
      const cleanTeacher = normalizeTeacher({
        ...teacher,
        id: safeId,
        academicYear: targetYear,
        semester: targetSem,
      });

      const periodCfg = resolvePeriodMasterConfig(latestCur.settings, targetYear, targetSem);
      const updatedMasterSubjects = addMissingSubjectsToMaster(
        periodCfg.masterSubjects,
        getTeacherSubjects(cleanTeacher)
      );
      const updatedMasterClasses = addMissingClassesToMaster(
        periodCfg.masterClasses,
        getAllTeacherClasses(cleanTeacher)
      );

      // Propagate renamed teacher name ONLY within same period
      const oldNameTrimmed = oldTeacher?.name.trim() || '';
      const newNameTrimmed = cleanTeacher.name.trim();
      const oldNameLower = oldNameTrimmed.toLowerCase();
      const nameRenamed =
        Boolean(oldNameTrimmed) &&
        Boolean(newNameTrimmed) &&
        oldNameTrimmed !== newNameTrimmed;

      const updatedSchedules: TeachingSchedule[] = [];
      const nextSchedules = nameRenamed
        ? latestCur.schedules.map((s) => {
            if (
              s.academicYear === targetYear &&
              s.semester === targetSem &&
              s.teacherName.trim().toLowerCase() === oldNameLower
            ) {
              const nextS = { ...s, teacherName: newNameTrimmed };
              updatedSchedules.push(nextS);
              return nextS;
            }
            return s;
          })
        : latestCur.schedules;

      const updatedStudents: Student[] = [];
      const nextStudents = nameRenamed
        ? latestCur.students.map((st) => {
            if (!doesRecordBelongToPeriod(st, targetYear, targetSem, baseline)) return st;
            const matchesHomeroom = st.homeroomTeacher.trim().toLowerCase() === oldNameLower;
            const matchesCounselor = st.counselorTeacher.trim().toLowerCase() === oldNameLower;
            if (!matchesHomeroom && !matchesCounselor) return st;
            const nextSt = {
              ...st,
              ...(matchesHomeroom ? { homeroomTeacher: newNameTrimmed } : {}),
              ...(matchesCounselor ? { counselorTeacher: newNameTrimmed } : {}),
            };
            updatedStudents.push(nextSt);
            return nextSt;
          })
        : latestCur.students;

      const settingsTeacherRenamed =
        nameRenamed && latestCur.settings.teacherName.trim().toLowerCase() === oldNameLower;
      const settingsPrincipalRenamed =
        nameRenamed && latestCur.settings.principalName.trim().toLowerCase() === oldNameLower;

      const isBootstrap =
        normalizeEmailId(latestCur.session.email) === DEFAULT_ADMIN_EMAIL;

      let nextAccounts = latestCur.accounts;
      let syncedAccount: UserAccount | null = null;
      let accountAuditEntry: AuditLogEntry | null = null;

      if (accountSyncPlan) {
        const {
          emailLower,
          previousAccountId,
          existingAccount,
          resolvedUsername,
          resolvedHasPassword,
          resolvedRole,
          resolvedAccountStatus,
        } = accountSyncPlan;

        syncedAccount = normalizeAccount(
          {
            id: emailLower,
            name: cleanTeacher.name,
            email: emailLower,
            username: resolvedUsername,
            hasPassword: resolvedHasPassword,
            role: resolvedRole,
            nip: cleanTeacher.nip,
            status: resolvedAccountStatus,
            lastLogin: existingAccount?.lastLogin ?? '-',
            signatureImage: existingAccount?.signatureImage || '',
            schoolStampImage:
              resolvedRole === 'Kepala Sekolah'
                ? existingAccount?.schoolStampImage || ''
                : '',
          },
          ''
        );

        const filteredAccounts =
          previousAccountId && previousAccountId !== DEFAULT_ADMIN_EMAIL
            ? latestCur.accounts.filter((a) => a.id !== previousAccountId)
            : latestCur.accounts;
        const alreadyAccount = filteredAccounts.some((a) => a.id === emailLower);
        nextAccounts = alreadyAccount
          ? filteredAccounts.map((a) => (a.id === emailLower ? syncedAccount! : a))
          : [...filteredAccounts, syncedAccount];

        accountAuditEntry = buildAuditLogEntry(latestCur, {
          action: existingAccount ? 'update' : 'create',
          entityType: 'account',
          entityId: emailLower,
          summary: `${existingAccount ? 'Memperbarui' : 'Menambah'} akun ${syncedAccount.name} (${syncedAccount.role})`,
        });
      } else {
        let accIdx = findMatchingAccountIndexForTeacher(latestCur.accounts, cleanTeacher);
        if (accIdx < 0 && oldTeacher) {
          accIdx = findMatchingAccountIndexForTeacher(latestCur.accounts, oldTeacher);
        }
        if (accIdx >= 0) {
          const targetAcc = latestCur.accounts[accIdx];
          const targetEmail = normalizeEmailId(targetAcc.email || targetAcc.id);
          const mappedRole = mapPositionToAccountRole(cleanTeacher.position);
          const nextRole: AccountRole =
            targetEmail === DEFAULT_ADMIN_EMAIL
              ? 'Admin'
              : mappedRole || targetAcc.role;
          const nextStatus: 'Aktif' | 'Nonaktif' =
            targetEmail === DEFAULT_ADMIN_EMAIL
              ? 'Aktif'
              : cleanTeacher.status === 'Nonaktif'
                ? 'Nonaktif'
                : 'Aktif';
          const nextName = cleanTeacher.name.trim() || targetAcc.name;
          const nextNip = cleanTeacher.nip.trim();

          if (
            nextName !== targetAcc.name ||
            nextNip !== targetAcc.nip ||
            nextRole !== targetAcc.role ||
            nextStatus !== targetAcc.status
          ) {
            syncedAccount = normalizeAccount(
              {
                ...targetAcc,
                name: nextName,
                nip: nextNip,
                role: nextRole,
                status: nextStatus,
              },
              ''
            );
            nextAccounts = latestCur.accounts.map((a, idx) =>
              idx === accIdx ? syncedAccount! : a
            );
          }
        }
      }

      const isCurrentAccountSynced =
        syncedAccount &&
        normalizeEmailId(latestCur.session.accountId || latestCur.session.email) ===
          normalizeEmailId(syncedAccount.email || syncedAccount.id);

      const hasSettingsChanges = Boolean(
        updatedMasterSubjects ||
          updatedMasterClasses ||
          settingsTeacherRenamed ||
          settingsPrincipalRenamed
      );

      let nextSettings = latestCur.settings;
      if (hasSettingsChanges) {
        if (updatedMasterSubjects || updatedMasterClasses) {
          nextSettings = patchActivePeriodMasterFields(
            nextSettings,
            {
              ...(updatedMasterSubjects ? { masterSubjects: updatedMasterSubjects } : {}),
              ...(updatedMasterClasses ? { masterClasses: updatedMasterClasses } : {}),
            },
            targetYear,
            targetSem
          );
        }
        nextSettings = {
          ...nextSettings,
          ...(settingsTeacherRenamed ? { teacherName: newNameTrimmed } : {}),
          ...(settingsPrincipalRenamed ? { principalName: newNameTrimmed } : {}),
        };
      }

      const baseNextDb: PortalDatabase = {
        ...latestCur,
        teachers: existsLocally
          ? latestCur.teachers.map((t) => (t.id === safeId ? cleanTeacher : t))
          : [...latestCur.teachers, cleanTeacher],
        schedules: nextSchedules,
        students: nextStudents,
        accounts: nextAccounts,
        settings: nextSettings,
        session: isCurrentAccountSynced && syncedAccount
          ? {
              ...latestCur.session,
              accountId: syncedAccount.id,
              username: syncedAccount.username || latestCur.session.username || '',
              userName: syncedAccount.name,
              userRole: isBootstrap ? 'Admin' : syncedAccount.role,
            }
          : latestCur.session,
      };
      const auditEntry = buildAuditLogEntry(latestCur, {
        action: existsLocally ? 'update' : 'create',
        entityType: 'teacher',
        entityId: safeId,
        summary: `${existsLocally ? 'Memperbarui' : 'Menambah'} data guru ${cleanTeacher.name}`,
        academicYear: targetYear,
        semester: targetSem,
      });
      let nextDb = appendAuditLogToDb(baseNextDb, auditEntry);
      if (accountAuditEntry) {
        nextDb = appendAuditLogToDb(nextDb, accountAuditEntry);
      }
      setDb(nextDb);

      if (authModeRef.current === 'credentials') {
        await trackSyncWrite(() => pushSnapshotToServer(nextDb), false);
        return { ok: true };
      }

      return trackSyncWrite(async () => {
        try {
          await upsertDocSafe(
            'teachers',
            safeId,
            cleanTeacher as unknown as Record<string, unknown>
          );
          const batchOps: BatchWriteOp[] = [];
          if (hasSettingsChanges) {
            const settingsSnap = await getDoc(doc(firestoreDb, 'settings', 'global'));
            if (settingsSnap.exists()) {
              batchOps.push({
                type: 'update',
                collectionName: 'settings',
                docId: 'global',
                data: {
                  masterSubjects: nextSettings.masterSubjects,
                  masterClasses: nextSettings.masterClasses,
                  periodConfigs: nextSettings.periodConfigs,
                  ...(settingsTeacherRenamed ? { teacherName: newNameTrimmed } : {}),
                  ...(settingsPrincipalRenamed ? { principalName: newNameTrimmed } : {}),
                  serverUpdatedAt: serverTimestamp(),
                },
              });
            }
          }
          updatedSchedules.forEach((sch) => {
            batchOps.push({
              type: 'update',
              collectionName: 'schedules',
              docId: sch.id,
              data: { teacherName: sch.teacherName, serverUpdatedAt: serverTimestamp() },
            });
          });
          updatedStudents.forEach((st) => {
            batchOps.push({
              type: 'update',
              collectionName: 'students',
              docId: st.id,
              data: {
                homeroomTeacher: st.homeroomTeacher,
                counselorTeacher: st.counselorTeacher,
                serverUpdatedAt: serverTimestamp(),
              },
            });
          });
          if (
            accountSyncPlan?.previousAccountId &&
            accountSyncPlan.previousAccountId !== accountSyncPlan.emailLower &&
            accountSyncPlan.previousAccountId !== DEFAULT_ADMIN_EMAIL
          ) {
            batchOps.push({
              type: 'delete',
              collectionName: 'accounts',
              docId: accountSyncPlan.previousAccountId,
            });
            batchOps.push({
              type: 'delete',
              collectionName: 'credential_sync',
              docId: accountSyncPlan.previousAccountId,
            });
          }
          if (syncedAccount) {
            const accSnap = await getDoc(doc(firestoreDb, 'accounts', syncedAccount.id));
            if (accSnap.exists()) {
              const existingAccData = accSnap.data() as Record<string, unknown>;
              const accPayload: Record<string, unknown> = {
                ...syncedAccount,
                serverUpdatedAt: serverTimestamp(),
              };
              if (existingAccData.serverCreatedAt !== undefined) {
                accPayload.serverCreatedAt = existingAccData.serverCreatedAt;
              }
              batchOps.push({
                type: 'set',
                collectionName: 'accounts',
                docId: syncedAccount.id,
                data: accPayload,
              });
            } else {
              batchOps.push({
                type: 'set',
                collectionName: 'accounts',
                docId: syncedAccount.id,
                data: {
                  ...syncedAccount,
                  serverCreatedAt: serverTimestamp(),
                  serverUpdatedAt: serverTimestamp(),
                },
              });
            }
          }
          if (accountSyncPlan?.syncedCredentialRecord && syncedAccount) {
            const credSnap = await getDoc(doc(firestoreDb, 'credential_sync', syncedAccount.id));
            batchOps.push({
              type: credSnap.exists() ? 'update' : 'set',
              collectionName: 'credential_sync',
              docId: syncedAccount.id,
              data: credSnap.exists()
                ? {
                    ...accountSyncPlan.syncedCredentialRecord,
                    serverUpdatedAt: serverTimestamp(),
                  }
                : {
                    ...accountSyncPlan.syncedCredentialRecord,
                    serverCreatedAt: serverTimestamp(),
                    serverUpdatedAt: serverTimestamp(),
                  },
            });
          }
          if (batchOps.length > 0) {
            await commitBatchChunked(batchOps);
          }
          await persistAuditLogAsync(auditEntry);
          if (accountAuditEntry) {
            await persistAuditLogAsync(accountAuditEntry);
          }
          await syncStaffScopesToFirestore(nextDb);
          await pushSnapshotToServer(nextDb, true);
          return { ok: true };
        } catch (err) {
          reportFirestoreError(
            err,
            existsLocally ? OperationType.UPDATE : OperationType.CREATE,
            `teachers/${safeId}`
          );
          return {
            ok: false,
            error: 'Gagal menyimpan data guru atau akun ke database.',
          };
        }
      });
    },
    [
      getActiveBearerToken,
      persistAuditLogAsync,
      pushSnapshotToServer,
      reportFirestoreError,
      syncAdminCredentialsWithCloud,
      syncStaffScopesToFirestore,
      trackSyncWrite,
    ]
  );

  const batchUpdateTeachers = useCallback(
    (incomingTeachers: Teacher[]) => {
      if (incomingTeachers.length === 0) return;
      const cur = dbRef.current;
      if (!isSessionAdmin(cur.session)) return;
      const activeYear = (cur.session.academicYear || cur.settings.academicYear).trim();
      const activeSem: SemesterType = cur.session.semester === 'Genap' ? 'Genap' : 'Ganjil';
      const normalized = incomingTeachers.map((t, idx) =>
        normalizeTeacher(
          {
            ...t,
            academicYear: t.academicYear || activeYear,
            semester: t.semester || activeSem,
          },
          idx
        )
      );
      const updateMap = new Map(normalized.map((t) => [t.id, t]));
      const existingIds = new Set(cur.teachers.map((t) => t.id));
      const nextTeachers = [
        ...cur.teachers.map((t) => updateMap.get(t.id) ?? t),
        ...normalized.filter((t) => !existingIds.has(t.id)),
      ];

      const periodCfg = resolvePeriodMasterConfig(cur.settings, activeYear, activeSem);
      const updatedMasterSubjects = addMissingSubjectsToMaster(
        periodCfg.masterSubjects,
        normalized.flatMap((t) => getTeacherSubjects(t))
      );
      const updatedMasterClasses = addMissingClassesToMaster(
        periodCfg.masterClasses,
        normalized.flatMap((t) => getAllTeacherClasses(t))
      );
      const nextSettings =
        updatedMasterSubjects || updatedMasterClasses
          ? patchActivePeriodMasterFields(
              cur.settings,
              {
                ...(updatedMasterSubjects ? { masterSubjects: updatedMasterSubjects } : {}),
                ...(updatedMasterClasses ? { masterClasses: updatedMasterClasses } : {}),
              },
              activeYear,
              activeSem
            )
          : cur.settings;

      const baseNextDb: PortalDatabase = {
        ...cur,
        teachers: nextTeachers,
        settings: nextSettings,
      };
      const auditEntry = buildAuditLogEntry(cur, {
        action: 'update',
        entityType: 'teacher',
        entityId: 'batch',
        summary: `Memperbarui massal ${normalized.length} data guru`,
        academicYear: activeYear,
        semester: activeSem,
      });
      const nextDb = appendAuditLogToDb(baseNextDb, auditEntry);
      setDb(nextDb);

      if (authModeRef.current === 'credentials') {
        void trackSyncWrite(() => pushSnapshotToServer(nextDb), false);
        return;
      }

      void trackSyncWrite(async () => {
        try {
          const ops: BatchWriteOp[] = normalized.map((t) => ({
            type: existingIds.has(t.id) ? 'update' : 'set',
            collectionName: 'teachers',
            docId: t.id,
            data: existingIds.has(t.id)
              ? { ...t, serverUpdatedAt: serverTimestamp() }
              : {
                  ...t,
                  serverCreatedAt: serverTimestamp(),
                  serverUpdatedAt: serverTimestamp(),
                },
          }));
          if (updatedMasterSubjects || updatedMasterClasses) {
            const settingsSnap = await getDoc(doc(firestoreDb, 'settings', 'global'));
            if (settingsSnap.exists()) {
              ops.push({
                type: 'update',
                collectionName: 'settings',
                docId: 'global',
                data: {
                  masterSubjects: nextSettings.masterSubjects,
                  masterClasses: nextSettings.masterClasses,
                  periodConfigs: nextSettings.periodConfigs,
                  serverUpdatedAt: serverTimestamp(),
                },
              });
            }
          }
          await commitBatchChunked(ops);
          await persistAuditLogAsync(auditEntry);
          await syncStaffScopesToFirestore(nextDb);
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(err, OperationType.UPDATE, 'teachers');
        }
      });
    },
    [persistAuditLogAsync, pushSnapshotToServer, reportFirestoreError, syncStaffScopesToFirestore, trackSyncWrite]
  );

  const importTeachersBatch = useCallback(
    (incoming: Omit<Teacher, 'id'>[]) => {
      const cur = dbRef.current;
      if (!isSessionAdmin(cur.session)) return { added: 0, updated: 0 };
      const activeYear = (cur.session.academicYear || cur.settings.academicYear).trim();
      const activeSem: SemesterType = cur.session.semester === 'Genap' ? 'Genap' : 'Ganjil';
      const baseline = resolveBaselinePeriod(cur.settings);
      const periodCfg = resolvePeriodMasterConfig(cur.settings, activeYear, activeSem);

      let added = 0;
      let updated = 0;
      const next = [...cur.teachers];
      const recordsToSave: Teacher[] = [];

      incoming.forEach((item, idx) => {
        if (!item.name.trim()) return;
        const existingIdx = item.nip
          ? next.findIndex(
              (t) =>
                doesRecordBelongToPeriod(t, activeYear, activeSem, baseline) &&
                t.nip.trim().toLowerCase() === item.nip.trim().toLowerCase()
            )
          : -1;
        if (existingIdx >= 0) {
          const merged = normalizeTeacher(
            {
              ...next[existingIdx],
              ...item,
              photo: item.photo || next[existingIdx].photo,
              academicYear: activeYear,
              semester: activeSem,
            },
            idx
          );
          next[existingIdx] = merged;
          recordsToSave.push(merged);
          updated += 1;
        } else {
          const id = makePeriodScopedId(
            'tch',
            activeYear,
            activeSem,
            `tch-${Date.now()}-${idx}-${Math.random().toString(36).slice(2, 6)}`
          );
          const record = normalizeTeacher(
            { ...item, id, academicYear: activeYear, semester: activeSem },
            idx
          );
          next.push(record);
          recordsToSave.push(record);
          added += 1;
        }
      });

      if (recordsToSave.length === 0) return { added: 0, updated: 0 };

      const updatedMasterSubjects = addMissingSubjectsToMaster(
        periodCfg.masterSubjects,
        recordsToSave.flatMap((r) => getTeacherSubjects(r))
      );
      const updatedMasterClasses = addMissingClassesToMaster(
        periodCfg.masterClasses,
        recordsToSave.flatMap((r) => getAllTeacherClasses(r))
      );
      const nextSettings =
        updatedMasterSubjects || updatedMasterClasses
          ? patchActivePeriodMasterFields(
              cur.settings,
              {
                ...(updatedMasterSubjects ? { masterSubjects: updatedMasterSubjects } : {}),
                ...(updatedMasterClasses ? { masterClasses: updatedMasterClasses } : {}),
              },
              activeYear,
              activeSem
            )
          : cur.settings;

      const baseNextDb: PortalDatabase = {
        ...cur,
        teachers: next,
        settings: nextSettings,
      };
      const auditEntry = buildAuditLogEntry(cur, {
        action: 'import',
        entityType: 'teacher',
        entityId: 'batch',
        summary: `Mengimpor data guru (${added} baru, ${updated} diperbarui)`,
        academicYear: activeYear,
        semester: activeSem,
      });
      const nextDb = appendAuditLogToDb(baseNextDb, auditEntry);
      setDb(nextDb);

      if (authModeRef.current === 'credentials') {
        void trackSyncWrite(() => pushSnapshotToServer(nextDb), false);
        return { added, updated };
      }

      void trackSyncWrite(async () => {
        try {
          const existingSnap = await getDocs(collection(firestoreDb, 'teachers'));
          const existingIds = new Set(existingSnap.docs.map((d) => d.id));
          const ops: BatchWriteOp[] = recordsToSave.map((rec) => {
            const existsInDb = existingIds.has(rec.id);
            return {
              type: existsInDb ? 'update' : 'set',
              collectionName: 'teachers',
              docId: rec.id,
              data: existsInDb
                ? { ...rec, serverUpdatedAt: serverTimestamp() }
                : {
                    ...rec,
                    serverCreatedAt: serverTimestamp(),
                    serverUpdatedAt: serverTimestamp(),
                  },
            };
          });
          if (updatedMasterSubjects || updatedMasterClasses) {
            const settingsSnap = await getDoc(doc(firestoreDb, 'settings', 'global'));
            if (settingsSnap.exists()) {
              ops.push({
                type: 'update',
                collectionName: 'settings',
                docId: 'global',
                data: {
                  masterSubjects: nextSettings.masterSubjects,
                  masterClasses: nextSettings.masterClasses,
                  periodConfigs: nextSettings.periodConfigs,
                  serverUpdatedAt: serverTimestamp(),
                },
              });
            }
          }
          await commitBatchChunked(ops);
          await persistAuditLogAsync(auditEntry);
          await syncStaffScopesToFirestore(nextDb);
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(err, OperationType.WRITE, 'teachers');
        }
      });

      return { added, updated };
    },
    [persistAuditLogAsync, pushSnapshotToServer, reportFirestoreError, syncStaffScopesToFirestore, trackSyncWrite]
  );

  const deleteTeacher = useCallback(
    (teacherId: string) => {
      const cur = dbRef.current;
      if (!isSessionAdmin(cur.session)) return;
      const clearSelectedPreset =
        cur.settings.reportPrintPreferences.selectedTeacherId === teacherId;
      const nextPrefs = clearSelectedPreset
        ? { ...cur.settings.reportPrintPreferences, selectedTeacherId: '' }
        : cur.settings.reportPrintPreferences;

      const targetTeacher = cur.teachers.find((t) => t.id === teacherId);
      const baseNextDb: PortalDatabase = {
        ...cur,
        teachers: cur.teachers.filter((t) => t.id !== teacherId),
        settings: clearSelectedPreset
          ? { ...cur.settings, reportPrintPreferences: nextPrefs }
          : cur.settings,
      };
      const auditEntry = buildAuditLogEntry(cur, {
        action: 'delete',
        entityType: 'teacher',
        entityId: teacherId,
        summary: `Menghapus data guru ${targetTeacher?.name || teacherId}`,
      });
      const nextDb = appendAuditLogToDb(baseNextDb, auditEntry);
      setDb(nextDb);

      if (authModeRef.current === 'credentials') {
        void trackSyncWrite(() => pushSnapshotToServer(nextDb), false);
        return;
      }

      void trackSyncWrite(async () => {
        try {
          await deleteDoc(doc(firestoreDb, 'teachers', teacherId));
          if (clearSelectedPreset) {
            const settingsSnap = await getDoc(doc(firestoreDb, 'settings', 'global'));
            if (settingsSnap.exists()) {
              await updateDoc(doc(firestoreDb, 'settings', 'global'), {
                reportPrintPreferences: nextPrefs,
                serverUpdatedAt: serverTimestamp(),
              });
            }
          }
          await persistAuditLogAsync(auditEntry);
          await syncStaffScopesToFirestore(nextDb);
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(err, OperationType.DELETE, `teachers/${teacherId}`);
        }
      });
    },
    [persistAuditLogAsync, pushSnapshotToServer, reportFirestoreError, syncStaffScopesToFirestore, trackSyncWrite]
  );

  const deleteTeachersBatch = useCallback(
    (ids: string[]) => {
      if (ids.length === 0) return;
      const cur = dbRef.current;
      if (!isSessionAdmin(cur.session)) return;
      const idSet = new Set(ids);
      const clearSelectedPreset = Boolean(
        cur.settings.reportPrintPreferences.selectedTeacherId &&
          idSet.has(cur.settings.reportPrintPreferences.selectedTeacherId)
      );
      const nextPrefs = clearSelectedPreset
        ? { ...cur.settings.reportPrintPreferences, selectedTeacherId: '' }
        : cur.settings.reportPrintPreferences;

      const baseNextDb: PortalDatabase = {
        ...cur,
        teachers: cur.teachers.filter((t) => !idSet.has(t.id)),
        settings: clearSelectedPreset
          ? { ...cur.settings, reportPrintPreferences: nextPrefs }
          : cur.settings,
      };
      const auditEntry = buildAuditLogEntry(cur, {
        action: 'delete',
        entityType: 'teacher',
        entityId: 'batch',
        summary: `Menghapus massal ${ids.length} data guru`,
      });
      const nextDb = appendAuditLogToDb(baseNextDb, auditEntry);
      setDb(nextDb);

      if (authModeRef.current === 'credentials') {
        void trackSyncWrite(() => pushSnapshotToServer(nextDb), false);
        return;
      }

      const ops: BatchWriteOp[] = ids.map((id) => ({
        type: 'delete',
        collectionName: 'teachers',
        docId: id,
      }));
      void trackSyncWrite(async () => {
        try {
          if (clearSelectedPreset) {
            const settingsSnap = await getDoc(doc(firestoreDb, 'settings', 'global'));
            if (settingsSnap.exists()) {
              ops.push({
                type: 'update',
                collectionName: 'settings',
                docId: 'global',
                data: {
                  reportPrintPreferences: nextPrefs,
                  serverUpdatedAt: serverTimestamp(),
                },
              });
            }
          }
          await commitBatchChunked(ops);
          await persistAuditLogAsync(auditEntry);
          await syncStaffScopesToFirestore(nextDb);
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(err, OperationType.DELETE, 'teachers');
        }
      });
    },
    [persistAuditLogAsync, pushSnapshotToServer, reportFirestoreError, syncStaffScopesToFirestore, trackSyncWrite]
  );

  const syncTeachersFromAccounts = useCallback((): {
    added: number;
    updated: number;
    scheduleLinks: number;
  } => {
    const cur = dbRef.current;
    if (!isSessionAdmin(cur.session)) {
      return { added: 0, updated: 0, scheduleLinks: 0 };
    }
    const activeYear = (cur.session.academicYear || cur.settings.academicYear).trim();
    const activeSem: SemesterType = cur.session.semester === 'Genap' ? 'Genap' : 'Ganjil';
    const baseline = resolveBaselinePeriod(cur.settings);
    const periodCfg = resolvePeriodMasterConfig(cur.settings, activeYear, activeSem);
    const defaultSubject = periodCfg.masterSubjects[0] || '-';

    const periodTeachers = cur.teachers.filter((t) =>
      doesRecordBelongToPeriod(t, activeYear, activeSem, baseline)
    );
    const otherTeachers = cur.teachers.filter(
      (t) => !doesRecordBelongToPeriod(t, activeYear, activeSem, baseline)
    );
    const modifiedIds = new Set<string>();
    const addedIds = new Set<string>();
    let added = 0;
    let updated = 0;
    let scheduleLinks = 0;

    // 1. Sync Accounts -> Period Teachers
    cur.accounts.forEach((acc) => {
      if (!acc.name.trim()) return;
      const matchIdx = findMatchingTeacherIndex(periodTeachers, acc);
      if (matchIdx < 0) {
        const teacher = buildTeacherFromAccount(acc, defaultSubject, {
          academicYear: activeYear,
          semester: activeSem,
        });
        periodTeachers.push(teacher);
        addedIds.add(teacher.id);
        modifiedIds.add(teacher.id);
        added += 1;
      } else {
        const { teacher: merged, changed } = mergeTeacherWithAccount(
          periodTeachers[matchIdx],
          acc,
          defaultSubject
        );
        if (changed) {
          periodTeachers[matchIdx] = merged;
          modifiedIds.add(merged.id);
          updated += 1;
        }
      }
    });

    // 2. Sync Active Period Schedules -> Period Teachers
    cur.schedules.forEach((sch) => {
      if (sch.academicYear !== activeYear || sch.semester !== activeSem) return;
      const schTeacherLower = sch.teacherName.trim().toLowerCase();
      if (!schTeacherLower || !sch.subject.trim() || !sch.className.trim()) return;
      if (isNonTeachingSubjectLabel(sch.subject)) return;
      const tIdx = periodTeachers.findIndex(
        (t) => t.name.trim().toLowerCase() === schTeacherLower
      );
      if (tIdx < 0) return;
      const res = assignClassToTeacherSubject(
        periodTeachers[tIdx],
        sch.subject,
        sch.className,
        true
      );
      if (res.changed) {
        const normalized = normalizeTeacher({
          ...res.teacher,
          academicYear: activeYear,
          semester: activeSem,
        });
        periodTeachers[tIdx] = normalized;
        if (!addedIds.has(normalized.id) && !modifiedIds.has(normalized.id)) {
          updated += 1;
        }
        modifiedIds.add(normalized.id);
        scheduleLinks += 1;
      }
    });

    const recordsToSave = periodTeachers.filter((t) => modifiedIds.has(t.id));

    // 3. Sync Period Teachers -> Period Master Mapel & Master Kelas
    const updatedMasterSubjects = addMissingSubjectsToMaster(
      periodCfg.masterSubjects,
      periodTeachers.flatMap((t) => getTeacherSubjects(t))
    );
    const updatedMasterClasses = addMissingClassesToMaster(
      periodCfg.masterClasses,
      periodTeachers.flatMap((t) => getAllTeacherClasses(t))
    );

    if (
      recordsToSave.length === 0 &&
      !updatedMasterSubjects &&
      !updatedMasterClasses
    ) {
      return { added: 0, updated: 0, scheduleLinks: 0 };
    }

    const nextSettings =
      updatedMasterSubjects || updatedMasterClasses
        ? patchActivePeriodMasterFields(
            cur.settings,
            {
              ...(updatedMasterSubjects ? { masterSubjects: updatedMasterSubjects } : {}),
              ...(updatedMasterClasses ? { masterClasses: updatedMasterClasses } : {}),
            },
            activeYear,
            activeSem
          )
        : cur.settings;

    const baseNextDb: PortalDatabase = {
      ...cur,
      teachers: [...otherTeachers, ...periodTeachers],
      settings: nextSettings,
    };
    const auditEntry = buildAuditLogEntry(cur, {
      action: 'sync',
      entityType: 'teacher',
      entityId: 'accounts-sync',
      summary: `Sinkronisasi guru dari akun & jadwal (${added} baru, ${updated} diperbarui)`,
      academicYear: activeYear,
      semester: activeSem,
    });
    const nextDb = appendAuditLogToDb(baseNextDb, auditEntry);
    setDb(nextDb);

    if (authModeRef.current === 'credentials') {
      void trackSyncWrite(() => pushSnapshotToServer(nextDb), false);
      return { added, updated, scheduleLinks };
    }

    void trackSyncWrite(async () => {
      try {
        const ops: BatchWriteOp[] = [];
        if (recordsToSave.length > 0) {
          const existingSnap = await getDocs(collection(firestoreDb, 'teachers'));
          const existingIds = new Set(existingSnap.docs.map((d) => d.id));
          recordsToSave.forEach((rec) => {
            const existsInDb = existingIds.has(rec.id);
            ops.push({
              type: existsInDb ? 'update' : 'set',
              collectionName: 'teachers',
              docId: rec.id,
              data: existsInDb
                ? { ...rec, serverUpdatedAt: serverTimestamp() }
                : {
                    ...rec,
                    serverCreatedAt: serverTimestamp(),
                    serverUpdatedAt: serverTimestamp(),
                  },
            });
          });
        }
        if (updatedMasterSubjects || updatedMasterClasses) {
          const settingsSnap = await getDoc(doc(firestoreDb, 'settings', 'global'));
          if (settingsSnap.exists()) {
            ops.push({
              type: 'update',
              collectionName: 'settings',
              docId: 'global',
              data: {
                masterSubjects: nextSettings.masterSubjects,
                masterClasses: nextSettings.masterClasses,
                periodConfigs: nextSettings.periodConfigs,
                serverUpdatedAt: serverTimestamp(),
              },
            });
          }
        }
        if (ops.length > 0) {
          await commitBatchChunked(ops);
        }
        await persistAuditLogAsync(auditEntry);
        await syncStaffScopesToFirestore(nextDb);
        await pushSnapshotToServer(nextDb, true);
      } catch (err) {
        reportFirestoreError(err, OperationType.WRITE, 'teachers');
      }
    });

    return { added, updated, scheduleLinks };
  }, [persistAuditLogAsync, pushSnapshotToServer, reportFirestoreError, syncStaffScopesToFirestore, trackSyncWrite]);

  useEffect(() => {
    if (!db.session.isLoggedIn || dataLoading || autoSyncedTeachersRef.current) return;
    if (!isSessionAdmin(db.session)) return;
    if (db.accounts.length === 0) return;
    autoSyncedTeachersRef.current = true;
    if (db.teachers.length === 0) {
      syncTeachersFromAccounts();
    }
  }, [db.session, db.teachers.length, db.accounts.length, dataLoading, syncTeachersFromAccounts]);

  // User Accounts (keyed by normalized lowercase email)
  const upsertAccount = useCallback(
    async (
      account: UserAccount,
      previousId?: string,
      credentials?: { username?: string; password?: string }
    ): Promise<{ ok: boolean; error?: string }> => {
      const emailLower = normalizeEmailId(account.email || account.id);
      const isBootstrap =
        normalizeEmailId(dbRef.current.session.email) === DEFAULT_ADMIN_EMAIL;
      const isAdminSession =
        isBootstrap || dbRef.current.session.userRole === 'Admin';
      const isSelfEdit =
        normalizeEmailId(dbRef.current.session.accountId || dbRef.current.session.email) ===
        emailLower;

      if (!isAdminSession && !isSelfEdit) {
        return {
          ok: false,
          error: 'Hanya Admin yang dapat mengubah data akun pengguna lain.',
        };
      }

      let resolvedUsername = (credentials?.username ?? account.username ?? '')
        .trim()
        .toLowerCase();
      let resolvedHasPassword = Boolean(account.hasPassword);
      let syncedCredentialRecord: CredentialSyncRecord | null = null;

      if (credentials !== undefined || resolvedUsername) {
        try {
          if (
            authModeRef.current === 'google' &&
            isAdminSession &&
            auth.currentUser &&
            (serverCredentialsCountRef.current === null || serverCredentialsCountRef.current === 0)
          ) {
            await syncAdminCredentialsWithCloud(auth.currentUser);
          }
          const token = await getActiveBearerToken();
          if (token) {
            const res = await fetch('/api/accounts/credentials', {
              method: 'POST',
              headers: {
                'Content-Type': 'application/json',
                Authorization: `Bearer ${token}`,
              },
              body: JSON.stringify({
                accountId: emailLower,
                previousId,
                username: resolvedUsername,
                password: credentials?.password || '',
                email: emailLower,
                name: account.name,
                role: account.role,
                nip: account.nip,
                status: account.status,
                signatureImage: account.signatureImage,
                schoolStampImage: account.schoolStampImage,
              }),
            });
            const json = (await res.json()) as {
              ok?: boolean;
              error?: string;
              meta?: { username: string; hasPassword: boolean };
              credentialRecord?: CredentialSyncRecord;
            };
            if (!res.ok || !json.ok) {
              return {
                ok: false,
                error: json.error || 'Gagal menyimpan kredensial username/password.',
              };
            }
            if (json.meta) {
              resolvedUsername = json.meta.username;
              resolvedHasPassword =
                Boolean(json.meta.hasPassword) ||
                (!credentials?.password && Boolean(resolvedUsername) && Boolean(account.hasPassword));
              if (previousId && previousId !== emailLower) {
                delete credentialsMetaRef.current[previousId];
              }
              credentialsMetaRef.current[emailLower] = {
                username: resolvedUsername,
                hasPassword: resolvedHasPassword,
              };
              if (json.meta.hasPassword && resolvedUsername) {
                setServerHasCredentials(true);
                serverCredentialsCountRef.current = Math.max(serverCredentialsCountRef.current || 0, 1);
              }
            }
            if (json.credentialRecord && json.credentialRecord.passwordHash && json.credentialRecord.salt) {
              syncedCredentialRecord = json.credentialRecord;
            }
          }
        } catch {
          return {
            ok: false,
            error: 'Gagal terhubung ke server untuk menyimpan kredensial login.',
          };
        }
      }

      const existingAccountSelf = dbRef.current.accounts.find((a) => a.id === emailLower);
      const effectiveRole = isAdminSession
        ? account.role
        : existingAccountSelf?.role || dbRef.current.session.userRole || 'Guru Mapel';
      const effectiveStatus = isAdminSession
        ? account.status
        : existingAccountSelf?.status || 'Aktif';

      const cleanAccount = normalizeAccount(
        {
          ...account,
          id: emailLower,
          email: emailLower,
          role: effectiveRole,
          status: effectiveStatus,
          username: resolvedUsername,
          hasPassword: resolvedHasPassword,
          schoolStampImage:
            effectiveRole === 'Kepala Sekolah' ? account.schoolStampImage : '',
        },
        ''
      );

      const filtered = previousId
        ? dbRef.current.accounts.filter((a) => a.id !== previousId)
        : dbRef.current.accounts;
      const already = filtered.some((a) => a.id === emailLower);
      const nextAccounts = already
        ? filtered.map((a) => (a.id === emailLower ? cleanAccount : a))
        : [...filtered, cleanAccount];
      const isCurrent =
        normalizeEmailId(dbRef.current.session.accountId || dbRef.current.session.email) ===
        emailLower;

      let syncedTeacher: Teacher | null = null;
      let nextTeachers = dbRef.current.teachers;
      if (isAdminSession) {
        const curSettings = dbRef.current.settings;
        const activeYear = (dbRef.current.session.academicYear || curSettings.academicYear).trim();
        const activeSem: SemesterType = dbRef.current.session.semester === 'Genap' ? 'Genap' : 'Ganjil';
        const baseline = resolveBaselinePeriod(curSettings);
        const periodCfg = resolvePeriodMasterConfig(curSettings, activeYear, activeSem);
        const defaultSubject = periodCfg.masterSubjects[0] || '-';
        const periodTeachers = dbRef.current.teachers.filter((t) =>
          doesRecordBelongToPeriod(t, activeYear, activeSem, baseline)
        );
        const matchTeacherIdx = findMatchingTeacherIndex(periodTeachers, cleanAccount);
        if (matchTeacherIdx < 0) {
          syncedTeacher = buildTeacherFromAccount(cleanAccount, defaultSubject, {
            academicYear: activeYear,
            semester: activeSem,
          });
          nextTeachers = [...dbRef.current.teachers, syncedTeacher];
        } else {
          const targetOld = periodTeachers[matchTeacherIdx];
          const { teacher: merged, changed } = mergeTeacherWithAccount(
            targetOld,
            cleanAccount,
            defaultSubject
          );
          if (changed) {
            syncedTeacher = merged;
            nextTeachers = dbRef.current.teachers.map((t) =>
              t.id === targetOld.id ? merged : t
            );
          }
        }
      }

      const baseNextDb: PortalDatabase = {
        ...dbRef.current,
        teachers: nextTeachers,
        accounts: nextAccounts,
        session: isCurrent
          ? {
              ...dbRef.current.session,
              accountId: cleanAccount.id,
              username: cleanAccount.username || dbRef.current.session.username || '',
              userName: cleanAccount.name,
              userRole: isBootstrap ? 'Admin' : cleanAccount.role,
            }
          : dbRef.current.session,
      };
      const auditEntry = buildAuditLogEntry(baseNextDb, {
        action: already ? 'update' : 'create',
        entityType: 'account',
        entityId: emailLower,
        summary: `${already ? 'Memperbarui' : 'Menambah'} akun ${cleanAccount.name} (${cleanAccount.role})`,
      });
      const nextDb = appendAuditLogToDb(baseNextDb, auditEntry);
      setDb(nextDb);

      if (authModeRef.current === 'credentials') {
        await trackSyncWrite(() => pushSnapshotToServer(nextDb), false);
        return { ok: true };
      }

      return trackSyncWrite(async () => {
        try {
          const targetRef = doc(firestoreDb, 'accounts', emailLower);
          const targetSnap = await getDoc(targetRef);
          const ops: BatchWriteOp[] = [];
          if (
            isAdminSession &&
            previousId &&
            previousId !== emailLower &&
            previousId !== DEFAULT_ADMIN_EMAIL
          ) {
            ops.push({ type: 'delete', collectionName: 'accounts', docId: previousId });
            ops.push({ type: 'delete', collectionName: 'credential_sync', docId: previousId });
          }
          if (targetSnap.exists()) {
            const existingData = targetSnap.data() as Record<string, unknown>;
            if (isAdminSession) {
              const payload: Record<string, unknown> = {
                ...cleanAccount,
                serverUpdatedAt: serverTimestamp(),
              };
              if (existingData.serverCreatedAt !== undefined) {
                payload.serverCreatedAt = existingData.serverCreatedAt;
              }
              ops.push({
                type: 'set',
                collectionName: 'accounts',
                docId: emailLower,
                data: payload,
              });
            } else {
              ops.push({
                type: 'update',
                collectionName: 'accounts',
                docId: emailLower,
                data: {
                  name: cleanAccount.name,
                  nip: cleanAccount.nip,
                  signatureImage: cleanAccount.signatureImage,
                  schoolStampImage: cleanAccount.schoolStampImage,
                  serverUpdatedAt: serverTimestamp(),
                },
              });
            }
          } else {
            ops.push({
              type: 'set',
              collectionName: 'accounts',
              docId: emailLower,
              data: {
                ...cleanAccount,
                serverCreatedAt: serverTimestamp(),
                serverUpdatedAt: serverTimestamp(),
              },
            });
          }
          if (isAdminSession && syncedTeacher) {
            const teacherSnap = await getDoc(doc(firestoreDb, 'teachers', syncedTeacher.id));
            ops.push({
              type: teacherSnap.exists() ? 'update' : 'set',
              collectionName: 'teachers',
              docId: syncedTeacher.id,
              data: teacherSnap.exists()
                ? { ...syncedTeacher, serverUpdatedAt: serverTimestamp() }
                : {
                    ...syncedTeacher,
                    serverCreatedAt: serverTimestamp(),
                    serverUpdatedAt: serverTimestamp(),
                  },
            });
          }
          if (isAdminSession && syncedCredentialRecord) {
            const credSyncSnap = await getDoc(doc(firestoreDb, 'credential_sync', emailLower));
            ops.push({
              type: credSyncSnap.exists() ? 'update' : 'set',
              collectionName: 'credential_sync',
              docId: emailLower,
              data: credSyncSnap.exists()
                ? { ...syncedCredentialRecord, serverUpdatedAt: serverTimestamp() }
                : {
                    ...syncedCredentialRecord,
                    serverCreatedAt: serverTimestamp(),
                    serverUpdatedAt: serverTimestamp(),
                  },
            });
          }
          await commitBatchChunked(ops);
          await persistAuditLogAsync(auditEntry);
          if (isAdminSession) {
            await syncStaffScopesToFirestore(nextDb);
          }
          await pushSnapshotToServer(nextDb, true);
          return { ok: true };
        } catch (err) {
          reportFirestoreError(err, OperationType.WRITE, `accounts/${emailLower}`);
          return { ok: false, error: 'Gagal menyimpan akun ke database.' };
        }
      });
    },
    [getActiveBearerToken, persistAuditLogAsync, pushSnapshotToServer, reportFirestoreError, syncAdminCredentialsWithCloud, syncStaffScopesToFirestore, trackSyncWrite]
  );

  const importAccountsBatch = useCallback(
    (incoming: Omit<UserAccount, 'id' | 'lastLogin'>[]) => {
      if (!isSessionAdmin(dbRef.current.session)) return { added: 0, updated: 0 };
      let added = 0;
      let updated = 0;
      const next = [...dbRef.current.accounts];
      const normalizedRecords: UserAccount[] = [];

      incoming.forEach((item) => {
        const emailLower = normalizeEmailId(item.email);
        if (!item.name.trim() || !emailLower || !emailLower.includes('@')) return;
        const existingIdx = next.findIndex(
          (a) => normalizeEmailId(a.email) === emailLower
        );
        if (existingIdx >= 0) {
          const merged = normalizeAccount(
            {
              ...next[existingIdx],
              ...item,
              id: emailLower,
              email: emailLower,
              signatureImage: item.signatureImage || next[existingIdx].signatureImage,
              schoolStampImage: item.schoolStampImage || next[existingIdx].schoolStampImage,
            },
            ''
          );
          next[existingIdx] = merged;
          normalizedRecords.push(merged);
          updated += 1;
        } else {
          const created = normalizeAccount(
            {
              ...item,
              id: emailLower,
              email: emailLower,
              lastLogin: '-',
              schoolStampImage:
                item.role === 'Kepala Sekolah'
                  ? item.schoolStampImage || dbRef.current.settings.defaultSchoolStampImage
                  : '',
            },
            ''
          );
          next.push(created);
          normalizedRecords.push(created);
          added += 1;
        }
      });

      if (normalizedRecords.length === 0) return { added: 0, updated: 0 };

      const curSettings = dbRef.current.settings;
      const activeYear = (dbRef.current.session.academicYear || curSettings.academicYear).trim();
      const activeSem: SemesterType = dbRef.current.session.semester === 'Genap' ? 'Genap' : 'Ganjil';
      const baseline = resolveBaselinePeriod(curSettings);
      const periodCfg = resolvePeriodMasterConfig(curSettings, activeYear, activeSem);
      const periodTeachers = dbRef.current.teachers.filter((t) =>
        doesRecordBelongToPeriod(t, activeYear, activeSem, baseline)
      );
      const otherTeachers = dbRef.current.teachers.filter(
        (t) => !doesRecordBelongToPeriod(t, activeYear, activeSem, baseline)
      );
      const newSyncedTeachers: Teacher[] = [];
      const defaultSubject = periodCfg.masterSubjects[0] || '-';
      normalizedRecords.forEach((acc) => {
        const matchIdx = findMatchingTeacherIndex(periodTeachers, acc);
        if (matchIdx < 0) {
          const t = buildTeacherFromAccount(acc, defaultSubject, {
            academicYear: activeYear,
            semester: activeSem,
          });
          periodTeachers.push(t);
          newSyncedTeachers.push(t);
        } else {
          const { teacher: merged, changed } = mergeTeacherWithAccount(
            periodTeachers[matchIdx],
            acc,
            defaultSubject
          );
          if (changed) {
            periodTeachers[matchIdx] = merged;
            newSyncedTeachers.push(merged);
          }
        }
      });
      const nextTeachers = [...otherTeachers, ...periodTeachers];

      const baseNextDb: PortalDatabase = {
        ...dbRef.current,
        teachers: nextTeachers,
        accounts: next,
      };
      const auditEntry = buildAuditLogEntry(dbRef.current, {
        action: 'import',
        entityType: 'account',
        entityId: 'batch',
        summary: `Mengimpor akun pengguna (${added} baru, ${updated} diperbarui)`,
      });
      const nextDb = appendAuditLogToDb(baseNextDb, auditEntry);
      setDb(nextDb);

      if (authModeRef.current === 'credentials') {
        void trackSyncWrite(() => pushSnapshotToServer(nextDb), false);
        return { added, updated };
      }

      void trackSyncWrite(async () => {
        try {
          const existingSnap = await getDocs(collection(firestoreDb, 'accounts'));
          const existingMap = new Map(
            existingSnap.docs.map((d) => [d.id, d.data() as Record<string, unknown>])
          );
          const ops: BatchWriteOp[] = normalizedRecords.map((rec) => {
            const existingData = existingMap.get(rec.id);
            if (existingData) {
              const payload: Record<string, unknown> = {
                ...rec,
                serverUpdatedAt: serverTimestamp(),
              };
              if (existingData.serverCreatedAt !== undefined) {
                payload.serverCreatedAt = existingData.serverCreatedAt;
              }
              return {
                type: 'set',
                collectionName: 'accounts',
                docId: rec.id,
                data: payload,
              };
            }
            return {
              type: 'set',
              collectionName: 'accounts',
              docId: rec.id,
              data: {
                ...rec,
                serverCreatedAt: serverTimestamp(),
                serverUpdatedAt: serverTimestamp(),
              },
            };
          });
          if (newSyncedTeachers.length > 0) {
            const existingTeachersSnap = await getDocs(collection(firestoreDb, 'teachers'));
            const existingTeacherIds = new Set(existingTeachersSnap.docs.map((d) => d.id));
            newSyncedTeachers.forEach((t) => {
              const existsInDb = existingTeacherIds.has(t.id);
              ops.push({
                type: existsInDb ? 'update' : 'set',
                collectionName: 'teachers',
                docId: t.id,
                data: existsInDb
                  ? { ...t, serverUpdatedAt: serverTimestamp() }
                  : {
                      ...t,
                      serverCreatedAt: serverTimestamp(),
                      serverUpdatedAt: serverTimestamp(),
                    },
              });
            });
          }
          await commitBatchChunked(ops);
          await persistAuditLogAsync(auditEntry);
          await syncStaffScopesToFirestore(nextDb);
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(err, OperationType.WRITE, 'accounts');
        }
      });

      return { added, updated };
    },
    [persistAuditLogAsync, pushSnapshotToServer, reportFirestoreError, syncStaffScopesToFirestore, trackSyncWrite]
  );

  const deleteAccount = useCallback(
    (accountId: string) => {
      if (!isSessionAdmin(dbRef.current.session)) return;
      const normalized = normalizeEmailId(accountId);
      if (normalized === DEFAULT_ADMIN_EMAIL) return;
      const baseNextDb: PortalDatabase = {
        ...dbRef.current,
        accounts: dbRef.current.accounts.filter((a) => a.id !== accountId),
      };
      const auditEntry = buildAuditLogEntry(dbRef.current, {
        action: 'delete',
        entityType: 'account',
        entityId: normalized,
        summary: `Menghapus akun pengguna ${normalized}`,
      });
      const nextDb = appendAuditLogToDb(baseNextDb, auditEntry);
      setDb(nextDb);
      delete credentialsMetaRef.current[normalized];

      void (async () => {
        try {
          const token = await getActiveBearerToken();
          if (token) {
            await fetch(`/api/accounts/credentials/${encodeURIComponent(normalized)}`, {
              method: 'DELETE',
              headers: { Authorization: `Bearer ${token}` },
            });
          }
        } catch {
          // Non-fatal
        }
      })();

      if (authModeRef.current === 'credentials') {
        void trackSyncWrite(() => pushSnapshotToServer(nextDb), false);
        return;
      }

      void trackSyncWrite(async () => {
        try {
          const ops: BatchWriteOp[] = [
            { type: 'delete', collectionName: 'accounts', docId: accountId },
          ];
          const credSyncSnap = await getDoc(doc(firestoreDb, 'credential_sync', normalized));
          if (credSyncSnap.exists()) {
            ops.push({ type: 'delete', collectionName: 'credential_sync', docId: normalized });
          }
          await commitBatchChunked(ops);
          await persistAuditLogAsync(auditEntry);
          await syncStaffScopesToFirestore(nextDb);
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(err, OperationType.DELETE, `accounts/${accountId}`);
        }
      });
    },
    [getActiveBearerToken, persistAuditLogAsync, pushSnapshotToServer, reportFirestoreError, syncStaffScopesToFirestore, trackSyncWrite]
  );

  const deleteAccountsBatch = useCallback(
    (ids: string[]) => {
      if (!isSessionAdmin(dbRef.current.session)) return;
      const idSet = new Set(ids);
      const currentEmail = normalizeEmailId(dbRef.current.session.email);
      const deletableIds = dbRef.current.accounts
        .filter(
          (a) =>
            idSet.has(a.id) &&
            normalizeEmailId(a.email) !== currentEmail &&
            normalizeEmailId(a.email) !== DEFAULT_ADMIN_EMAIL
        )
        .map((a) => a.id);

      if (deletableIds.length === 0) return;
      const delSet = new Set(deletableIds);

      const baseNextDb: PortalDatabase = {
        ...dbRef.current,
        accounts: dbRef.current.accounts.filter((a) => !delSet.has(a.id)),
      };
      const auditEntry = buildAuditLogEntry(dbRef.current, {
        action: 'delete',
        entityType: 'account',
        entityId: 'batch',
        summary: `Menghapus massal ${deletableIds.length} akun pengguna`,
      });
      const nextDb = appendAuditLogToDb(baseNextDb, auditEntry);
      setDb(nextDb);

      void (async () => {
        try {
          const token = await getActiveBearerToken();
          if (token) {
            await Promise.all(
              deletableIds.map((id) =>
                fetch(`/api/accounts/credentials/${encodeURIComponent(id)}`, {
                  method: 'DELETE',
                  headers: { Authorization: `Bearer ${token}` },
                })
              )
            );
          }
        } catch {
          // Non-fatal
        }
      })();

      if (authModeRef.current === 'credentials') {
        void trackSyncWrite(() => pushSnapshotToServer(nextDb), false);
        return;
      }

      void trackSyncWrite(async () => {
        try {
          const ops: BatchWriteOp[] = deletableIds.map((id) => ({
            type: 'delete',
            collectionName: 'accounts',
            docId: id,
          }));
          const credSnap = await getDocs(collection(firestoreDb, 'credential_sync'));
          const existingCredIds = new Set(credSnap.docs.map((d) => d.id));
          deletableIds.forEach((id) => {
            const norm = normalizeEmailId(id);
            if (existingCredIds.has(norm)) {
              ops.push({ type: 'delete', collectionName: 'credential_sync', docId: norm });
            }
          });
          await commitBatchChunked(ops);
          await persistAuditLogAsync(auditEntry);
          await syncStaffScopesToFirestore(nextDb);
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(err, OperationType.DELETE, 'accounts');
        }
      });
    },
    [getActiveBearerToken, persistAuditLogAsync, pushSnapshotToServer, reportFirestoreError, syncStaffScopesToFirestore, trackSyncWrite]
  );

  // Settings
  const updateSettings = useCallback(
    (updater: (prev: SystemSettings) => SystemSettings) => {
      if (!isSessionAdmin(dbRef.current.session)) return;
      const prevSettings = dbRef.current.settings;
      const updatedRaw = updater(prevSettings);
      const nextSettings = normalizeSettings(updatedRaw);

      const prevYear = prevSettings.academicYear.trim();
      const prevSem: SemesterType = prevSettings.semester === 'Genap' ? 'Genap' : 'Ganjil';
      const nextYear = nextSettings.academicYear.trim();
      const nextSem: SemesterType = nextSettings.semester === 'Genap' ? 'Genap' : 'Ganjil';
      const periodChanged = prevYear !== nextYear || prevSem !== nextSem;

      const nextPeriodConfigs: Record<string, PeriodMasterConfig> = {
        ...(nextSettings.periodConfigs || {}),
      };

      let finalSettings: SystemSettings = {
        ...nextSettings,
        baselineAcademicYear: nextSettings.baselineAcademicYear || prevYear,
        baselineSemester: nextSettings.baselineAcademicYear
          ? nextSettings.baselineSemester || 'Ganjil'
          : prevSem,
      };

      if (periodChanged) {
        // Save outgoing period master config before switching
        const prevKey = makePeriodKey(prevYear, prevSem);
        nextPeriodConfigs[prevKey] = buildPeriodConfigSnapshot(prevYear, prevSem, prevSettings);

        // Load or initialize clean config for incoming period
        const nextKey = makePeriodKey(nextYear, nextSem);
        const existingTargetCfg = nextPeriodConfigs[nextKey];
        const targetCfg: PeriodMasterConfig = existingTargetCfg
          ? {
              academicYear: nextYear,
              semester: nextSem,
              masterClasses: [...existingTargetCfg.masterClasses].slice(0, 100),
              masterSubjects: [...existingTargetCfg.masterSubjects].slice(0, 100),
              masterExamTypes:
                existingTargetCfg.masterExamTypes.length > 0
                  ? [...existingTargetCfg.masterExamTypes].slice(0, 50)
                  : [...DEFAULT_EXAM_TYPES],
              specialClassMemberships: normalizeSpecialClassMemberships(
                existingTargetCfg.specialClassMemberships
              ),
            }
          : {
              academicYear: nextYear,
              semester: nextSem,
              masterClasses: [],
              masterSubjects: [],
              masterExamTypes: [...DEFAULT_EXAM_TYPES],
              specialClassMemberships: {},
            };
        nextPeriodConfigs[nextKey] = targetCfg;

        finalSettings = {
          ...finalSettings,
          masterClasses: targetCfg.masterClasses,
          masterSubjects: targetCfg.masterSubjects,
          masterExamTypes: targetCfg.masterExamTypes,
          specialClassMemberships: targetCfg.specialClassMemberships || {},
          periodConfigs: nextPeriodConfigs,
        };
      } else {
        const activeKey = makePeriodKey(nextYear, nextSem);
        nextPeriodConfigs[activeKey] = buildPeriodConfigSnapshot(nextYear, nextSem, nextSettings);
        finalSettings = {
          ...finalSettings,
          periodConfigs: nextPeriodConfigs,
        };
      }

      const baseNextDb: PortalDatabase = {
        ...dbRef.current,
        settings: finalSettings,
        session: {
          ...dbRef.current.session,
          academicYear: finalSettings.academicYear,
          semester: finalSettings.semester,
        },
      };
      const auditEntry = buildAuditLogEntry(dbRef.current, {
        action: 'update',
        entityType: 'settings',
        entityId: 'global',
        summary: periodChanged
          ? `Mengubah periode aktif ke ${finalSettings.academicYear} (${finalSettings.semester}) & pengaturan`
          : `Memperbarui pengaturan sistem (${finalSettings.effectiveDayMode === '6-hari' ? '6 Hari Kerja' : '5 Hari Kerja'})`,
        academicYear: finalSettings.academicYear,
        semester: finalSettings.semester,
      });
      const nextDb = appendAuditLogToDb(baseNextDb, auditEntry);
      setDb(nextDb);

      if (authModeRef.current === 'credentials') {
        void trackSyncWrite(() => pushSnapshotToServer(nextDb), false);
        return;
      }

      void trackSyncWrite(async () => {
        try {
          await upsertDocSafe('settings', 'global', finalSettings as unknown as Record<string, unknown>);
          await persistAuditLogAsync(auditEntry);
          if (periodChanged) {
            await syncStaffScopesToFirestore(nextDb);
          }
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(err, OperationType.UPDATE, 'settings/global');
        }
      });
    },
    [persistAuditLogAsync, pushSnapshotToServer, reportFirestoreError, syncStaffScopesToFirestore, trackSyncWrite]
  );

  const setActivePeriod = useCallback(
    (academicYear: string, semester: SemesterType) => {
      const cleanYear = clampStr(academicYear, 32).trim();
      if (!cleanYear) return;
      const cleanSem: SemesterType = semester === 'Genap' ? 'Genap' : 'Ganjil';
      if (isSessionAdmin(dbRef.current.session)) {
        updateSettings((prev) => {
          const mergedYears = addMissingAcademicYearsToMaster(prev.masterAcademicYears, [cleanYear]);
          return {
            ...prev,
            academicYear: cleanYear,
            semester: cleanSem,
            masterAcademicYears: mergedYears || prev.masterAcademicYears,
          };
        });
        return;
      }
      // Non-admin role: switch active period locally without modifying global school settings
      localPeriodLockRef.current = true;
      setDb((prev) => {
        const mergedYears = addMissingAcademicYearsToMaster(prev.settings.masterAcademicYears, [cleanYear]);
        return {
          ...prev,
          settings: mergedYears
            ? { ...prev.settings, masterAcademicYears: mergedYears }
            : prev.settings,
          session: {
            ...prev.session,
            academicYear: cleanYear,
            semester: cleanSem,
          },
        };
      });
    },
    [updateSettings]
  );

  const pullDataBetweenPeriods = useCallback(
    async (options: PeriodPullOptions): Promise<PeriodPullResult> => {
      const emptyResult: PeriodPullResult = {
        masterClassesCopied: 0,
        masterSubjectsCopied: 0,
        masterExamTypesCopied: 0,
        specialClassesCopied: 0,
        studentsCopied: 0,
        studentsPromoted: 0,
        studentsGraduated: 0,
        studentsSkipped: 0,
        teachersCopied: 0,
        teachersSkipped: 0,
        schedulesCopied: 0,
        schedulesSkipped: 0,
      };
      const cur = dbRef.current;
      if (!isSessionAdmin(cur.session)) return emptyResult;

      const srcYear = clampStr(options.sourceAcademicYear, 32).trim();
      const srcSem: SemesterType = options.sourceSemester === 'Genap' ? 'Genap' : 'Ganjil';
      const tgtYear = clampStr(options.targetAcademicYear, 32).trim();
      const tgtSem: SemesterType = options.targetSemester === 'Genap' ? 'Genap' : 'Ganjil';

      if (!srcYear || !tgtYear || (srcYear === tgtYear && srcSem === tgtSem)) {
        return emptyResult;
      }

      const result: PeriodPullResult = { ...emptyResult };
      const isReplace = options.conflictStrategy === 'replace';
      const baseline = resolveBaselinePeriod(cur.settings);
      const srcCfg = resolvePeriodMasterConfig(cur.settings, srcYear, srcSem);
      const curTgtCfg = resolvePeriodMasterConfig(cur.settings, tgtYear, tgtSem);

      const nextPeriodConfigs: Record<string, PeriodMasterConfig> = {
        ...(cur.settings.periodConfigs || {}),
      };
      // Preserve current active period snapshot if missing
      const activeKey = makePeriodKey(cur.settings.academicYear, cur.settings.semester);
      if (!nextPeriodConfigs[activeKey]) {
        nextPeriodConfigs[activeKey] = buildPeriodConfigSnapshot(
          cur.settings.academicYear,
          cur.settings.semester,
          cur.settings
        );
      }

      const ops: BatchWriteOp[] = [];
      let nextStudents = [...cur.students];
      let nextTeachers = [...cur.teachers];
      let nextSchedules = [...cur.schedules];
      const studentIdMap = new Map<string, string>();
      const addedStudentClasses = new Set<string>();

      // 1. Pull Students
      if (options.pullStudents) {
        const srcStudents = getStudentsForPeriod(cur.students, cur.settings, srcYear, srcSem);
        const existingTgtStudents = getStudentsForPeriod(
          cur.students,
          cur.settings,
          tgtYear,
          tgtSem
        );
        const tgtIdSet = new Set(existingTgtStudents.map((s) => s.id));

        if (isReplace && existingTgtStudents.length > 0) {
          nextStudents = nextStudents.filter((s) => !tgtIdSet.has(s.id));
          existingTgtStudents.forEach((s) => {
            ops.push({ type: 'delete', collectionName: 'students', docId: s.id });
          });
        }

        const remainingTgtStudents = isReplace ? [] : existingTgtStudents;
        const usedIds = new Set(nextStudents.map((s) => s.id));
        const tgtByNis = new Map<string, Student>();
        const tgtByNameClass = new Map<string, Student>();
        remainingTgtStudents.forEach((st) => {
          const nisKey = st.nis.trim().toLowerCase();
          if (nisKey) tgtByNis.set(nisKey, st);
          tgtByNameClass.set(
            `${st.name.trim().toLowerCase()}||${st.className.trim().toLowerCase()}`,
            st
          );
        });

        srcStudents.forEach((st, idx) => {
          if (
            options.excludeGraduatedOrInactive &&
            (st.status === 'Lulus' || st.status === 'Pindah' || st.status === 'Nonaktif')
          ) {
            result.studentsSkipped += 1;
            return;
          }

          let nextClassName = st.className;
          let nextStatus = st.status;
          if (options.studentMode === 'promote') {
            const promo = promoteClassName(st.className);
            if (promo.graduated) {
              result.studentsGraduated += 1;
              if (options.excludeGraduatedOrInactive) {
                return;
              }
              nextStatus = 'Lulus';
            } else if (promo.nextClassName !== st.className) {
              nextClassName = promo.nextClassName;
              result.studentsPromoted += 1;
            }
          }

          const nisKey = st.nis.trim().toLowerCase();
          const nameClassKey = `${st.name.trim().toLowerCase()}||${nextClassName.trim().toLowerCase()}`;
          const conflictMatch =
            (nisKey ? tgtByNis.get(nisKey) : undefined) || tgtByNameClass.get(nameClassKey);

          if (!isReplace && conflictMatch) {
            studentIdMap.set(st.id, conflictMatch.id);
            result.studentsSkipped += 1;
            return;
          }

          let newId = makePeriodScopedId('st', tgtYear, tgtSem, `${st.id}-${idx}`);
          while (usedIds.has(newId)) {
            newId = makePeriodScopedId(
              'st',
              tgtYear,
              tgtSem,
              `${st.id}-${idx}-${Math.random().toString(36).slice(2, 6)}`
            );
          }
          usedIds.add(newId);

          const cloned = normalizeStudent(
            {
              ...st,
              id: newId,
              className: nextClassName,
              status: nextStatus,
              academicYear: tgtYear,
              semester: tgtSem,
            },
            idx
          );
          nextStudents.push(cloned);
          studentIdMap.set(st.id, cloned.id);
          if (cloned.className) addedStudentClasses.add(cloned.className);
          if (nisKey) tgtByNis.set(nisKey, cloned);
          tgtByNameClass.set(nameClassKey, cloned);

          ops.push({
            type: 'set',
            collectionName: 'students',
            docId: cloned.id,
            data: {
              ...cloned,
              serverCreatedAt: serverTimestamp(),
              serverUpdatedAt: serverTimestamp(),
            },
          });
          result.studentsCopied += 1;
        });
      }

      // 2. Pull Master Data & Special Classes
      let nextTgtCfg: PeriodMasterConfig = {
        academicYear: tgtYear,
        semester: tgtSem,
        masterClasses: [...curTgtCfg.masterClasses],
        masterSubjects: [...curTgtCfg.masterSubjects],
        masterExamTypes: [...curTgtCfg.masterExamTypes],
        specialClassMemberships: { ...(curTgtCfg.specialClassMemberships || {}) },
      };

      if (options.pullMasterData) {
        const srcSpecialSet = new Set(Object.keys(srcCfg.specialClassMemberships || {}));
        const transformedSrcClasses: string[] = [];
        srcCfg.masterClasses.forEach((cls) => {
          const clean = cls.trim();
          if (!clean) return;
          if (options.studentMode === 'promote' && !srcSpecialSet.has(clean)) {
            const promo = promoteClassName(clean);
            if (promo.graduated && options.excludeGraduatedOrInactive) return;
            transformedSrcClasses.push(promo.nextClassName);
          } else {
            transformedSrcClasses.push(clean);
          }
        });

        const baseClasses = isReplace ? [] : nextTgtCfg.masterClasses;
        const mergedClassSet = new Set(baseClasses);
        transformedSrcClasses.forEach((c) => {
          if (!mergedClassSet.has(c)) {
            mergedClassSet.add(c);
            result.masterClassesCopied += 1;
          }
        });
        addedStudentClasses.forEach((c) => mergedClassSet.add(c));
        nextTgtCfg.masterClasses = Array.from(mergedClassSet).sort(compareClassNames).slice(0, 100);

        const baseSubjects = isReplace ? [] : nextTgtCfg.masterSubjects;
        const subjLower = new Set(baseSubjects.map((s) => s.trim().toLowerCase()));
        const nextSubjs = [...baseSubjects];
        srcCfg.masterSubjects.forEach((s) => {
          const clean = s.trim();
          if (!clean || subjLower.has(clean.toLowerCase())) return;
          if (nextSubjs.length >= 100) return;
          subjLower.add(clean.toLowerCase());
          nextSubjs.push(clean);
          result.masterSubjectsCopied += 1;
        });
        nextTgtCfg.masterSubjects = nextSubjs;

        const baseExams = isReplace ? [] : nextTgtCfg.masterExamTypes;
        const examLower = new Set(baseExams.map((e) => e.trim().toLowerCase()));
        const nextExams = [...baseExams];
        srcCfg.masterExamTypes.forEach((e) => {
          const clean = e.trim();
          if (!clean || examLower.has(clean.toLowerCase())) return;
          if (nextExams.length >= 50) return;
          examLower.add(clean.toLowerCase());
          nextExams.push(clean);
          result.masterExamTypesCopied += 1;
        });
        nextTgtCfg.masterExamTypes =
          nextExams.length > 0 ? nextExams : [...DEFAULT_EXAM_TYPES];

        // Remap specialClassMemberships student IDs to target period students
        const tgtStudentsAfterPull = getStudentsForPeriod(
          nextStudents,
          cur.settings,
          tgtYear,
          tgtSem
        );
        const srcStudentsLookup = new Map(
          getStudentsForPeriod(cur.students, cur.settings, srcYear, srcSem).map((s) => [s.id, s])
        );
        const tgtByNisAfter = new Map<string, Student>();
        const tgtIdAfterSet = new Set(tgtStudentsAfterPull.map((s) => s.id));
        tgtStudentsAfterPull.forEach((s) => {
          if (s.nis.trim()) tgtByNisAfter.set(s.nis.trim().toLowerCase(), s);
        });

        const nextSpecial: Record<string, string[]> = isReplace
          ? {}
          : { ...(nextTgtCfg.specialClassMemberships || {}) };

        Object.entries(srcCfg.specialClassMemberships || {}).forEach(([cls, memberIds]) => {
          const mappedIds: string[] = [];
          memberIds.forEach((oldId) => {
            const mapped = studentIdMap.get(oldId);
            if (mapped) {
              mappedIds.push(mapped);
              return;
            }
            if (tgtIdAfterSet.has(oldId)) {
              mappedIds.push(oldId);
              return;
            }
            const srcSt = srcStudentsLookup.get(oldId);
            if (srcSt?.nis.trim()) {
              const matchedByNis = tgtByNisAfter.get(srcSt.nis.trim().toLowerCase());
              if (matchedByNis) mappedIds.push(matchedByNis.id);
            }
          });
          const mergedIds = Array.from(
            new Set([...(isReplace ? [] : nextSpecial[cls] || []), ...mappedIds])
          ).slice(0, 150);
          if (!(cls in nextSpecial)) {
            result.specialClassesCopied += 1;
          }
          nextSpecial[cls] = mergedIds;
          if (!nextTgtCfg.masterClasses.includes(cls) && nextTgtCfg.masterClasses.length < 100) {
            nextTgtCfg.masterClasses = [...nextTgtCfg.masterClasses, cls].sort(compareClassNames);
          }
        });
        nextTgtCfg.specialClassMemberships = normalizeSpecialClassMemberships(nextSpecial);
      } else if (addedStudentClasses.size > 0) {
        const mergedClassSet = new Set(nextTgtCfg.masterClasses);
        addedStudentClasses.forEach((c) => mergedClassSet.add(c));
        nextTgtCfg.masterClasses = Array.from(mergedClassSet).sort(compareClassNames).slice(0, 100);
      }

      // 3. Pull Teachers
      if (options.pullTeachers) {
        const srcTeachers = getTeachersForPeriod(cur.teachers, cur.settings, srcYear, srcSem);
        const existingTgtTeachers = getTeachersForPeriod(
          cur.teachers,
          cur.settings,
          tgtYear,
          tgtSem
        );
        const tgtTeacherIds = new Set(existingTgtTeachers.map((t) => t.id));

        if (isReplace && existingTgtTeachers.length > 0) {
          nextTeachers = nextTeachers.filter((t) => !tgtTeacherIds.has(t.id));
          existingTgtTeachers.forEach((t) => {
            ops.push({ type: 'delete', collectionName: 'teachers', docId: t.id });
          });
        }

        const remainingTgtTeachers = isReplace ? [] : existingTgtTeachers;
        const usedTeacherIds = new Set(nextTeachers.map((t) => t.id));
        const tgtEmails = new Set(
          remainingTgtTeachers.map((t) => normalizeEmailId(t.email || '')).filter(Boolean)
        );
        const tgtNips = new Set(
          remainingTgtTeachers.map((t) => t.nip.trim().toLowerCase()).filter(Boolean)
        );
        const tgtNames = new Set(
          remainingTgtTeachers.map((t) => t.name.trim().toLowerCase()).filter(Boolean)
        );

        srcTeachers.forEach((t, idx) => {
          const emailKey = normalizeEmailId(t.email || '');
          const nipKey = t.nip.trim().toLowerCase();
          const nameKey = t.name.trim().toLowerCase();

          if (
            !isReplace &&
            ((emailKey && tgtEmails.has(emailKey)) ||
              (nipKey && tgtNips.has(nipKey)) ||
              (nameKey && tgtNames.has(nameKey)))
          ) {
            result.teachersSkipped += 1;
            return;
          }

          let newId = makePeriodScopedId('tch', tgtYear, tgtSem, `${t.id}-${idx}`);
          while (usedTeacherIds.has(newId)) {
            newId = makePeriodScopedId(
              'tch',
              tgtYear,
              tgtSem,
              `${t.id}-${idx}-${Math.random().toString(36).slice(2, 6)}`
            );
          }
          usedTeacherIds.add(newId);

          const cloned = normalizeTeacher(
            {
              ...t,
              id: newId,
              academicYear: tgtYear,
              semester: tgtSem,
            },
            idx
          );
          nextTeachers.push(cloned);
          if (emailKey) tgtEmails.add(emailKey);
          if (nipKey) tgtNips.add(nipKey);
          if (nameKey) tgtNames.add(nameKey);

          ops.push({
            type: 'set',
            collectionName: 'teachers',
            docId: cloned.id,
            data: {
              ...cloned,
              serverCreatedAt: serverTimestamp(),
              serverUpdatedAt: serverTimestamp(),
            },
          });
          result.teachersCopied += 1;
        });

        // Also ensure teacher subjects & classes appear in target master lists
        const extraSubjs = addMissingSubjectsToMaster(
          nextTgtCfg.masterSubjects,
          nextTeachers
            .filter((t) => doesRecordBelongToPeriod(t, tgtYear, tgtSem, baseline))
            .flatMap((t) => getTeacherSubjects(t))
        );
        if (extraSubjs) nextTgtCfg.masterSubjects = extraSubjs;
        const extraClasses = addMissingClassesToMaster(
          nextTgtCfg.masterClasses,
          nextTeachers
            .filter((t) => doesRecordBelongToPeriod(t, tgtYear, tgtSem, baseline))
            .flatMap((t) => getAllTeacherClasses(t))
        );
        if (extraClasses) nextTgtCfg.masterClasses = extraClasses;
      }

      // 4. Pull Schedules
      if (options.pullSchedules) {
        const srcSchedules = cur.schedules.filter(
          (sc) => sc.academicYear === srcYear && sc.semester === srcSem
        );
        const existingTgtSchedules = cur.schedules.filter(
          (sc) => sc.academicYear === tgtYear && sc.semester === tgtSem
        );
        const tgtSchIdSet = new Set(existingTgtSchedules.map((sc) => sc.id));

        if (isReplace && existingTgtSchedules.length > 0) {
          nextSchedules = nextSchedules.filter((sc) => !tgtSchIdSet.has(sc.id));
          existingTgtSchedules.forEach((sc) => {
            ops.push({ type: 'delete', collectionName: 'schedules', docId: sc.id });
          });
        }

        const remainingTgtSchedules = isReplace ? [] : existingTgtSchedules;
        const schKeySet = new Set(
          remainingTgtSchedules.map(
            (sc) =>
              `${sc.day}|${sc.jamKe}|${sc.className}|${sc.subject}|${sc.teacherName}`.toLowerCase()
          )
        );
        const usedSchIds = new Set(nextSchedules.map((sc) => sc.id));

        srcSchedules.forEach((sc, idx) => {
          const dupKey = `${sc.day}|${sc.jamKe}|${sc.className}|${sc.subject}|${sc.teacherName}`.toLowerCase();
          if (!isReplace && schKeySet.has(dupKey)) {
            result.schedulesSkipped += 1;
            return;
          }
          let newId = makePeriodScopedId(
            'sch',
            tgtYear,
            tgtSem,
            `sch-${Date.now()}-${idx}-${Math.random().toString(36).slice(2, 6)}`
          );
          while (usedSchIds.has(newId)) {
            newId = makePeriodScopedId(
              'sch',
              tgtYear,
              tgtSem,
              `sch-${Date.now()}-${idx}-${Math.random().toString(36).slice(2, 8)}`
            );
          }
          usedSchIds.add(newId);
          schKeySet.add(dupKey);

          const cloned = normalizeSchedule(
            {
              ...sc,
              id: newId,
              academicYear: tgtYear,
              semester: tgtSem,
            },
            idx,
            tgtYear
          );
          nextSchedules.push(cloned);
          ops.push({
            type: 'set',
            collectionName: 'schedules',
            docId: cloned.id,
            data: {
              ...cloned,
              serverCreatedAt: serverTimestamp(),
              serverUpdatedAt: serverTimestamp(),
            },
          });
          result.schedulesCopied += 1;
        });
      }

      // 5. Commit Target Master Config & Settings
      const tgtKey = makePeriodKey(tgtYear, tgtSem);
      nextPeriodConfigs[tgtKey] = nextTgtCfg;
      const mergedYears =
        addMissingAcademicYearsToMaster(cur.settings.masterAcademicYears, [srcYear, tgtYear]) ||
        cur.settings.masterAcademicYears;

      const shouldActivate = Boolean(options.activateTargetPeriod);
      const isTargetAlreadyGlobalActive =
        cur.settings.academicYear === tgtYear && cur.settings.semester === tgtSem;

      const nextSettings: SystemSettings = normalizeSettings({
        ...cur.settings,
        baselineAcademicYear: cur.settings.baselineAcademicYear || baseline.academicYear,
        baselineSemester: cur.settings.baselineAcademicYear
          ? cur.settings.baselineSemester || baseline.semester
          : baseline.semester,
        masterAcademicYears: mergedYears,
        periodConfigs: nextPeriodConfigs,
        ...(shouldActivate
          ? {
              academicYear: tgtYear,
              semester: tgtSem,
              masterClasses: nextTgtCfg.masterClasses,
              masterSubjects: nextTgtCfg.masterSubjects,
              masterExamTypes: nextTgtCfg.masterExamTypes,
              specialClassMemberships: nextTgtCfg.specialClassMemberships || {},
            }
          : isTargetAlreadyGlobalActive
          ? {
              masterClasses: nextTgtCfg.masterClasses,
              masterSubjects: nextTgtCfg.masterSubjects,
              masterExamTypes: nextTgtCfg.masterExamTypes,
              specialClassMemberships: nextTgtCfg.specialClassMemberships || {},
            }
          : {}),
      });

      const baseNextDb: PortalDatabase = {
        ...cur,
        students: nextStudents,
        teachers: nextTeachers,
        schedules: nextSchedules,
        settings: nextSettings,
        session: shouldActivate
          ? {
              ...cur.session,
              academicYear: tgtYear,
              semester: tgtSem,
            }
          : cur.session,
      };
      const auditEntry = buildAuditLogEntry(cur, {
        action: 'period_transfer',
        entityType: 'period',
        entityId: `${srcYear}-${tgtYear}`,
        summary: `Tarik data periode ${srcYear} (${srcSem}) -> ${tgtYear} (${tgtSem})`,
        academicYear: tgtYear,
        semester: tgtSem,
      });
      const nextDb = appendAuditLogToDb(baseNextDb, auditEntry);
      setDb(nextDb);

      if (authModeRef.current === 'credentials') {
        await trackSyncWrite(() => pushSnapshotToServer(nextDb), false);
        return result;
      }

      await trackSyncWrite(async () => {
        try {
          const settingsSnap = await getDoc(doc(firestoreDb, 'settings', 'global'));
          ops.push({
            type: settingsSnap.exists() ? 'update' : 'set',
            collectionName: 'settings',
            docId: 'global',
            data: settingsSnap.exists()
              ? { ...nextSettings, serverUpdatedAt: serverTimestamp() }
              : {
                  ...nextSettings,
                  serverCreatedAt: serverTimestamp(),
                  serverUpdatedAt: serverTimestamp(),
                },
          });
          await commitBatchChunked(ops);
          await persistAuditLogAsync(auditEntry);
          await syncStaffScopesToFirestore(nextDb);
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(err, OperationType.WRITE, 'pullDataBetweenPeriods');
        }
      });

      return result;
    },
    [persistAuditLogAsync, pushSnapshotToServer, reportFirestoreError, syncStaffScopesToFirestore, trackSyncWrite]
  );

  const clearPeriodData = useCallback(
    async (academicYear: string, semester: SemesterType): Promise<{ deletedCount: number }> => {
      const cur = dbRef.current;
      if (!isSessionAdmin(cur.session)) return { deletedCount: 0 };
      const targetYear = clampStr(academicYear, 32).trim();
      if (!targetYear) return { deletedCount: 0 };
      const targetSem: SemesterType = semester === 'Genap' ? 'Genap' : 'Ganjil';
      const baseline = resolveBaselinePeriod(cur.settings);

      const delStudents = cur.students.filter((s) =>
        doesRecordBelongToPeriod(s, targetYear, targetSem, baseline)
      );
      const delTeachers = cur.teachers.filter((t) =>
        doesRecordBelongToPeriod(t, targetYear, targetSem, baseline)
      );
      const delSchedules = cur.schedules.filter(
        (sc) => sc.academicYear === targetYear && sc.semester === targetSem
      );
      const delJournals = cur.journals.filter(
        (j) => j.academicYear === targetYear && j.semester === targetSem
      );
      const delGrades = cur.grades.filter(
        (g) => g.academicYear === targetYear && g.semester === targetSem
      );
      const delGradeMatrices = (cur.gradeMatrices || []).filter(
        (m) => m.academicYear === targetYear && m.semester === targetSem
      );
      const delEvents = (cur.academicEvents || []).filter(
        (ev) => ev.academicYear === targetYear && ev.semester === targetSem
      );

      const stIdSet = new Set(delStudents.map((s) => s.id));
      const tchIdSet = new Set(delTeachers.map((t) => t.id));
      const schIdSet = new Set(delSchedules.map((s) => s.id));
      const jrnIdSet = new Set(delJournals.map((j) => j.id));
      const grdIdSet = new Set(delGrades.map((g) => g.id));
      const mtxIdSet = new Set(delGradeMatrices.map((m) => m.id));
      const evIdSet = new Set(delEvents.map((ev) => ev.id));

      const emptyCfg: PeriodMasterConfig = {
        academicYear: targetYear,
        semester: targetSem,
        masterClasses: [],
        masterSubjects: [],
        masterExamTypes: [...DEFAULT_EXAM_TYPES],
        specialClassMemberships: {},
      };
      const nextPeriodConfigs = {
        ...(cur.settings.periodConfigs || {}),
        [makePeriodKey(targetYear, targetSem)]: emptyCfg,
      };
      const isGlobalActive =
        cur.settings.academicYear === targetYear && cur.settings.semester === targetSem;

      const nextSettings: SystemSettings = normalizeSettings({
        ...cur.settings,
        baselineAcademicYear: cur.settings.baselineAcademicYear || baseline.academicYear,
        baselineSemester: cur.settings.baselineAcademicYear
          ? cur.settings.baselineSemester || baseline.semester
          : baseline.semester,
        periodConfigs: nextPeriodConfigs,
        ...(isGlobalActive
          ? {
              masterClasses: [],
              masterSubjects: [],
              masterExamTypes: [...DEFAULT_EXAM_TYPES],
              specialClassMemberships: {},
            }
          : {}),
      });

      const deletedCount =
        delStudents.length +
        delTeachers.length +
        delSchedules.length +
        delJournals.length +
        delGrades.length +
        delGradeMatrices.length +
        delEvents.length;

      const baseNextDb: PortalDatabase = {
        ...cur,
        students: cur.students.filter((s) => !stIdSet.has(s.id)),
        teachers: cur.teachers.filter((t) => !tchIdSet.has(t.id)),
        schedules: cur.schedules.filter((s) => !schIdSet.has(s.id)),
        journals: cur.journals.filter((j) => !jrnIdSet.has(j.id)),
        grades: cur.grades.filter((g) => !grdIdSet.has(g.id)),
        gradeMatrices: (cur.gradeMatrices || []).filter((m) => !mtxIdSet.has(m.id)),
        academicEvents: (cur.academicEvents || []).filter((ev) => !evIdSet.has(ev.id)),
        settings: nextSettings,
      };
      const auditEntry = buildAuditLogEntry(cur, {
        action: 'delete',
        entityType: 'period',
        entityId: `${targetYear}-${targetSem}`,
        summary: `Membersihkan ${deletedCount} data periode ${targetYear} (${targetSem})`,
        academicYear: targetYear,
        semester: targetSem,
      });
      const nextDb = appendAuditLogToDb(baseNextDb, auditEntry);
      setDb(nextDb);

      if (authModeRef.current === 'credentials') {
        await trackSyncWrite(() => pushSnapshotToServer(nextDb), false);
        return { deletedCount };
      }

      await trackSyncWrite(async () => {
        try {
          const ops: BatchWriteOp[] = [
            ...delStudents.map((s) => ({
              type: 'delete' as const,
              collectionName: 'students',
              docId: s.id,
            })),
            ...delTeachers.map((t) => ({
              type: 'delete' as const,
              collectionName: 'teachers',
              docId: t.id,
            })),
            ...delSchedules.map((s) => ({
              type: 'delete' as const,
              collectionName: 'schedules',
              docId: s.id,
            })),
            ...delJournals.map((j) => ({
              type: 'delete' as const,
              collectionName: 'journals',
              docId: j.id,
            })),
            ...delGrades.map((g) => ({
              type: 'delete' as const,
              collectionName: 'grades',
              docId: g.id,
            })),
            ...delGradeMatrices.map((m) => ({
              type: 'delete' as const,
              collectionName: 'grade_matrices',
              docId: m.id,
            })),
            ...delEvents.map((ev) => ({
              type: 'delete' as const,
              collectionName: 'academic_events',
              docId: ev.id,
            })),
          ];
          const settingsSnap = await getDoc(doc(firestoreDb, 'settings', 'global'));
          ops.push({
            type: settingsSnap.exists() ? 'update' : 'set',
            collectionName: 'settings',
            docId: 'global',
            data: settingsSnap.exists()
              ? { ...nextSettings, serverUpdatedAt: serverTimestamp() }
              : {
                  ...nextSettings,
                  serverCreatedAt: serverTimestamp(),
                  serverUpdatedAt: serverTimestamp(),
                },
          });
          await commitBatchChunked(ops);
          await persistAuditLogAsync(auditEntry);
          await syncStaffScopesToFirestore(nextDb);
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(err, OperationType.DELETE, 'clearPeriodData');
        }
      });

      return { deletedCount };
    },
    [persistAuditLogAsync, pushSnapshotToServer, reportFirestoreError, syncStaffScopesToFirestore, trackSyncWrite]
  );

  // Academic Calendar & Effective School Days
  const upsertAcademicEvent = useCallback(
    (event: AcademicCalendarEvent) => {
      const cur = dbRef.current;
      if (!isSessionAdmin(cur.session)) return;
      const safeId = toFirestoreSafeId(event.id || `cal-${Date.now()}`);
      const activeYear = (event.academicYear || cur.session.academicYear || cur.settings.academicYear).trim();
      const activeSem: SemesterType =
        event.semester === 'Genap'
          ? 'Genap'
          : event.semester === 'Ganjil'
          ? 'Ganjil'
          : cur.session.semester || cur.settings.semester || 'Ganjil';
      const existing = (cur.academicEvents || []).find((ev) => ev.id === safeId);
      const existsLocally = Boolean(existing);
      const cleanEvent = normalizeAcademicEvent(
        {
          ...event,
          id: safeId,
          academicYear: activeYear,
          semester: activeSem,
          updatedAt: new Date().toISOString(),
        },
        0,
        activeYear,
        activeSem
      );

      const nextEvents = existsLocally
        ? (cur.academicEvents || []).map((ev) => (ev.id === safeId ? cleanEvent : ev))
        : [...(cur.academicEvents || []), cleanEvent];
      nextEvents.sort((a, b) => a.startDate.localeCompare(b.startDate));

      const baseNextDb: PortalDatabase = {
        ...cur,
        academicEvents: nextEvents,
      };
      const auditEntry = buildAuditLogEntry(cur, {
        action: existsLocally ? 'update' : 'create',
        entityType: 'calendar',
        entityId: safeId,
        summary: `${existsLocally ? 'Memperbarui' : 'Menambah'} agenda kalender "${cleanEvent.title}" (${cleanEvent.startDate})`,
        academicYear: cleanEvent.academicYear,
        semester: cleanEvent.semester,
      });
      const nextDb = appendAuditLogToDb(baseNextDb, auditEntry);
      setDb(nextDb);

      if (authModeRef.current === 'credentials') {
        void trackSyncWrite(() => pushSnapshotToServer(nextDb), false);
        return;
      }

      void trackSyncWrite(async () => {
        try {
          await upsertDocSafe(
            'academic_events',
            safeId,
            cleanEvent as unknown as Record<string, unknown>
          );
          await persistAuditLogAsync(auditEntry);
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(
            err,
            existsLocally ? OperationType.UPDATE : OperationType.CREATE,
            `academic_events/${safeId}`
          );
        }
      });
    },
    [persistAuditLogAsync, pushSnapshotToServer, reportFirestoreError, trackSyncWrite]
  );

  const importAcademicEventsBatch = useCallback(
    (incoming: Omit<AcademicCalendarEvent, 'id' | 'updatedAt'>[]): number => {
      const cur = dbRef.current;
      if (!isSessionAdmin(cur.session) || incoming.length === 0) return 0;
      const fallbackYear = (cur.session.academicYear || cur.settings.academicYear).trim();
      const fallbackSem: SemesterType = cur.session.semester || cur.settings.semester || 'Ganjil';

      const existingKeys = new Set(
        (cur.academicEvents || []).map(
          (ev) =>
            `${ev.title.trim().toLowerCase()}|${ev.startDate}|${ev.endDate}|${ev.academicYear}|${ev.semester}`
        )
      );

      const created: AcademicCalendarEvent[] = [];
      incoming.forEach((raw, idx) => {
        const clean = normalizeAcademicEvent(
          {
            ...raw,
            id: `cal-${Date.now()}-${idx}-${Math.random().toString(36).slice(2, 6)}`,
            updatedAt: new Date().toISOString(),
          },
          idx,
          fallbackYear,
          fallbackSem
        );
        const key = `${clean.title.trim().toLowerCase()}|${clean.startDate}|${clean.endDate}|${clean.academicYear}|${clean.semester}`;
        if (existingKeys.has(key)) return;
        existingKeys.add(key);
        created.push(clean);
      });

      if (created.length === 0) return 0;

      const nextEvents = [...(cur.academicEvents || []), ...created].sort((a, b) =>
        a.startDate.localeCompare(b.startDate)
      );
      const baseNextDb: PortalDatabase = {
        ...cur,
        academicEvents: nextEvents,
      };
      const auditEntry = buildAuditLogEntry(cur, {
        action: 'import',
        entityType: 'calendar',
        entityId: 'batch',
        summary: `Menambahkan ${created.length} agenda/libur kalender akademik`,
        academicYear: fallbackYear,
        semester: fallbackSem,
      });
      const nextDb = appendAuditLogToDb(baseNextDb, auditEntry);
      setDb(nextDb);

      if (authModeRef.current === 'credentials') {
        void trackSyncWrite(() => pushSnapshotToServer(nextDb), false);
        return created.length;
      }

      const ops: BatchWriteOp[] = created.map((ev) => ({
        type: 'set',
        collectionName: 'academic_events',
        docId: ev.id,
        data: {
          ...ev,
          serverCreatedAt: serverTimestamp(),
          serverUpdatedAt: serverTimestamp(),
        },
      }));
      void trackSyncWrite(async () => {
        try {
          await commitBatchChunked(ops);
          await persistAuditLogAsync(auditEntry);
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(err, OperationType.WRITE, 'academic_events');
        }
      });

      return created.length;
    },
    [persistAuditLogAsync, pushSnapshotToServer, reportFirestoreError, trackSyncWrite]
  );

  const deleteAcademicEvent = useCallback(
    (eventId: string) => {
      const cur = dbRef.current;
      if (!isSessionAdmin(cur.session)) return;
      const target = (cur.academicEvents || []).find((ev) => ev.id === eventId);
      const baseNextDb: PortalDatabase = {
        ...cur,
        academicEvents: (cur.academicEvents || []).filter((ev) => ev.id !== eventId),
      };
      const auditEntry = buildAuditLogEntry(cur, {
        action: 'delete',
        entityType: 'calendar',
        entityId: eventId,
        summary: target
          ? `Menghapus agenda kalender "${target.title}" (${target.startDate})`
          : `Menghapus agenda kalender (${eventId})`,
        academicYear: target?.academicYear,
        semester: target?.semester,
      });
      const nextDb = appendAuditLogToDb(baseNextDb, auditEntry);
      setDb(nextDb);

      if (authModeRef.current === 'credentials') {
        void trackSyncWrite(() => pushSnapshotToServer(nextDb), false);
        return;
      }

      void trackSyncWrite(async () => {
        try {
          await deleteDoc(doc(firestoreDb, 'academic_events', eventId));
          await persistAuditLogAsync(auditEntry);
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(err, OperationType.DELETE, `academic_events/${eventId}`);
        }
      });
    },
    [persistAuditLogAsync, pushSnapshotToServer, reportFirestoreError, trackSyncWrite]
  );

  // Backup & Restore
  const restoreDatabase = useCallback(
    (incoming: PortalDatabase) => {
      if (!isSessionAdmin(dbRef.current.session)) return;
      const baseSettings = normalizeSettings(incoming.settings);
      const students = Array.isArray(incoming.students)
        ? incoming.students.map((s, idx) => normalizeStudent(s, idx))
        : [];
      const teachers = Array.isArray(incoming.teachers)
        ? incoming.teachers.map((t, idx) => normalizeTeacher(t, idx))
        : [];
      const schedules = Array.isArray(incoming.schedules)
        ? incoming.schedules.map((s, idx) => normalizeSchedule(s, idx, baseSettings.academicYear))
        : [];
      const journals = Array.isArray(incoming.journals)
        ? incoming.journals.map((j, idx) => normalizeJournal(j, idx, baseSettings.academicYear))
        : [];
      const grades = Array.isArray(incoming.grades)
        ? incoming.grades.map((g, idx) => normalizeGrade(g, idx, baseSettings.academicYear))
        : [];
      const gradeMatrices = Array.isArray(incoming.gradeMatrices)
        ? incoming.gradeMatrices.map((m, idx) =>
            normalizeGradeMatrix(m, idx, baseSettings.academicYear)
          )
        : [];
      const academicEvents = Array.isArray(incoming.academicEvents)
        ? incoming.academicEvents
            .map((ev, idx) =>
              normalizeAcademicEvent(ev, idx, baseSettings.academicYear, baseSettings.semester)
            )
            .sort((a, b) => a.startDate.localeCompare(b.startDate))
        : [];
      const allYears = addMissingAcademicYearsToMaster(baseSettings.masterAcademicYears, [
        ...schedules.map((s) => s.academicYear),
        ...journals.map((j) => j.academicYear),
        ...grades.map((g) => g.academicYear),
        ...gradeMatrices.map((m) => m.academicYear),
      ]);
      const mergedSettings = allYears
        ? { ...baseSettings, masterAcademicYears: allYears }
        : baseSettings;
      const incomingAccounts = Array.isArray(incoming.accounts)
        ? incoming.accounts
            .filter((a) => a.email && a.email.includes('@'))
            .map((a) => normalizeAccount(a, mergedSettings.defaultSchoolStampImage))
        : [];

      const baseNextDb: PortalDatabase = {
        ...dbRef.current,
        students,
        teachers,
        schedules,
        journals,
        grades,
        gradeMatrices,
        academicEvents,
        accounts: incomingAccounts.length > 0 ? incomingAccounts : dbRef.current.accounts,
        settings: mergedSettings,
        session: {
          ...dbRef.current.session,
          academicYear: mergedSettings.academicYear,
          semester: mergedSettings.semester,
        },
      };
      const auditEntry = buildAuditLogEntry(dbRef.current, {
        action: 'restore',
        entityType: 'database',
        entityId: 'backup',
        summary: `Memulihkan backup database (${students.length} siswa, ${journals.length} jurnal, ${grades.length} nilai)`,
        academicYear: mergedSettings.academicYear,
        semester: mergedSettings.semester,
      });
      const nextDb = appendAuditLogToDb(baseNextDb, auditEntry);
      setDb(nextDb);

      if (authModeRef.current === 'credentials') {
        void trackSyncWrite(() => pushSnapshotToServer(nextDb), false);
        return;
      }

      void trackSyncWrite(async () => {
        try {
          const ops: BatchWriteOp[] = [];
          const colNames = [
            'students',
            'teachers',
            'schedules',
            'journals',
            'grades',
            'grade_matrices',
            'academic_events',
          ] as const;
          for (const colName of colNames) {
            const snap = await getDocs(collection(firestoreDb, colName));
            snap.docs.forEach((d) => {
              ops.push({ type: 'delete', collectionName: colName, docId: d.id });
            });
          }

          students.forEach((s) =>
            ops.push({
              type: 'set',
              collectionName: 'students',
              docId: s.id,
              data: { ...s, serverCreatedAt: serverTimestamp(), serverUpdatedAt: serverTimestamp() },
            })
          );
          teachers.forEach((t) =>
            ops.push({
              type: 'set',
              collectionName: 'teachers',
              docId: t.id,
              data: { ...t, serverCreatedAt: serverTimestamp(), serverUpdatedAt: serverTimestamp() },
            })
          );
          schedules.forEach((s) =>
            ops.push({
              type: 'set',
              collectionName: 'schedules',
              docId: s.id,
              data: { ...s, serverCreatedAt: serverTimestamp(), serverUpdatedAt: serverTimestamp() },
            })
          );
          journals.forEach((j) =>
            ops.push({
              type: 'set',
              collectionName: 'journals',
              docId: j.id,
              data: { ...j, serverCreatedAt: serverTimestamp(), serverUpdatedAt: serverTimestamp() },
            })
          );
          grades.forEach((g) =>
            ops.push({
              type: 'set',
              collectionName: 'grades',
              docId: g.id,
              data: { ...g, serverCreatedAt: serverTimestamp(), serverUpdatedAt: serverTimestamp() },
            })
          );
          gradeMatrices.forEach((m) =>
            ops.push({
              type: 'set',
              collectionName: 'grade_matrices',
              docId: m.id,
              data: { ...m, serverCreatedAt: serverTimestamp(), serverUpdatedAt: serverTimestamp() },
            })
          );
          academicEvents.forEach((ev) =>
            ops.push({
              type: 'set',
              collectionName: 'academic_events',
              docId: ev.id,
              data: { ...ev, serverCreatedAt: serverTimestamp(), serverUpdatedAt: serverTimestamp() },
            })
          );
          const existingAccountsSnap = await getDocs(collection(firestoreDb, 'accounts'));
          const existingAccountsMap = new Map(
            existingAccountsSnap.docs.map((d) => [d.id, d.data() as Record<string, unknown>])
          );
          incomingAccounts.forEach((a) => {
            const existingData = existingAccountsMap.get(a.id);
            if (existingData) {
              const payload: Record<string, unknown> = {
                ...a,
                serverUpdatedAt: serverTimestamp(),
              };
              if (existingData.serverCreatedAt !== undefined) {
                payload.serverCreatedAt = existingData.serverCreatedAt;
              }
              ops.push({
                type: 'set',
                collectionName: 'accounts',
                docId: a.id,
                data: payload,
              });
            } else {
              ops.push({
                type: 'set',
                collectionName: 'accounts',
                docId: a.id,
                data: { ...a, serverCreatedAt: serverTimestamp(), serverUpdatedAt: serverTimestamp() },
              });
            }
          });
          const settingsSnap = await getDoc(doc(firestoreDb, 'settings', 'global'));
          ops.push({
            type: settingsSnap.exists() ? 'update' : 'set',
            collectionName: 'settings',
            docId: 'global',
            data: settingsSnap.exists()
              ? { ...mergedSettings, serverUpdatedAt: serverTimestamp() }
              : {
                  ...mergedSettings,
                  serverCreatedAt: serverTimestamp(),
                  serverUpdatedAt: serverTimestamp(),
                },
          });

          await commitBatchChunked(ops);
          await persistAuditLogAsync(auditEntry);
          await syncStaffScopesToFirestore(nextDb);
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(err, OperationType.WRITE, 'restoreDatabase');
        }
      });
    },
    [persistAuditLogAsync, pushSnapshotToServer, reportFirestoreError, syncStaffScopesToFirestore, trackSyncWrite]
  );

  const resetAllData = useCallback(() => {
    if (!isSessionAdmin(dbRef.current.session)) return;
    const cleanSettings = createDefaultSettings();
    const baseNextDb: PortalDatabase = {
      ...dbRef.current,
      students: [],
      teachers: [],
      schedules: [],
      journals: [],
      grades: [],
      gradeMatrices: [],
      academicEvents: [],
      settings: cleanSettings,
      session: {
        ...dbRef.current.session,
        academicYear: cleanSettings.academicYear,
        semester: cleanSettings.semester,
      },
    };
    const auditEntry = buildAuditLogEntry(dbRef.current, {
      action: 'reset',
      entityType: 'database',
      entityId: 'all',
      summary: 'Mereset seluruh data portal ke kondisi awal',
      academicYear: cleanSettings.academicYear,
      semester: cleanSettings.semester,
    });
    const nextDb = appendAuditLogToDb(baseNextDb, auditEntry);
    setDb(nextDb);

    if (authModeRef.current === 'credentials') {
      void trackSyncWrite(() => pushSnapshotToServer(nextDb), false);
      return;
    }

    void trackSyncWrite(async () => {
      try {
        const ops: BatchWriteOp[] = [];
        const colNames = [
          'students',
          'teachers',
          'schedules',
          'journals',
          'grades',
          'grade_matrices',
          'academic_events',
        ] as const;
        for (const colName of colNames) {
          const snap = await getDocs(collection(firestoreDb, colName));
          snap.docs.forEach((d) => {
            ops.push({ type: 'delete', collectionName: colName, docId: d.id });
          });
        }
        const settingsSnap = await getDoc(doc(firestoreDb, 'settings', 'global'));
        ops.push({
          type: settingsSnap.exists() ? 'update' : 'set',
          collectionName: 'settings',
          docId: 'global',
          data: settingsSnap.exists()
            ? { ...cleanSettings, serverUpdatedAt: serverTimestamp() }
            : {
                ...cleanSettings,
                serverCreatedAt: serverTimestamp(),
                serverUpdatedAt: serverTimestamp(),
              },
        });
        await commitBatchChunked(ops);
        await persistAuditLogAsync(auditEntry);
        await syncStaffScopesToFirestore(nextDb);
        await pushSnapshotToServer(nextDb, true);
      } catch (err) {
        reportFirestoreError(err, OperationType.WRITE, 'resetAllData');
      }
    });
  }, [persistAuditLogAsync, pushSnapshotToServer, reportFirestoreError, syncStaffScopesToFirestore, trackSyncWrite]);

  return {
    db,
    authLoading,
    signingIn,
    dataLoading,
    accessDeniedMessage,
    pendingUserEmail,
    fatalError,
    serverHasCredentials,
    syncing,
    lastSyncedAt,
    syncDatabaseNow,
    loginWithGoogle,
    loginWithCredentials,
    logout,
    upsertJournal,
    importJournalsBatch,
    importAttendanceBatch,
    moveJournalsClass,
    deleteJournals,
    batchUpdateJournals,
    upsertSchedule,
    importSchedulesBatch,
    deleteSchedule,
    deleteSchedules,
    upsertGradesBatch,
    deleteGradesForStudents,
    deleteGradesByIds,
    moveGradesSubject,
    upsertGradeMatrix,
    deleteGradeMatrix,
    renameGradeMatrixColumn,
    deleteGradeMatrixColumn,
    upsertStudent,
    importStudentsBatch,
    deleteStudent,
    deleteStudentsBatch,
    upsertTeacher,
    batchUpdateTeachers,
    importTeachersBatch,
    deleteTeacher,
    deleteTeachersBatch,
    syncTeachersFromAccounts,
    upsertAccount,
    importAccountsBatch,
    deleteAccount,
    deleteAccountsBatch,
    updateSettings,
    setActivePeriod,
    pullDataBetweenPeriods,
    clearPeriodData,
    upsertAcademicEvent,
    importAcademicEventsBatch,
    deleteAcademicEvent,
    restoreDatabase,
    resetAllData,
  };
}
