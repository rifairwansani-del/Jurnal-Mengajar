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
  onSnapshot,
  serverTimestamp,
  setDoc,
  updateDoc,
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
  AccountRole,
  GradeEntry,
  JournalEntry,
  PeriodMasterConfig,
  PeriodPullOptions,
  PeriodPullResult,
  PortalDatabase,
  ReportChartId,
  ReportPrintPreferences,
  ReportSectionId,
  SemesterType,
  SignaturePositionSettings,
  Student,
  SystemSettings,
  Teacher,
  TeachingSchedule,
  UserAccount,
} from '../types';
import {
  assignClassToTeacherSubject,
  compareClassNames,
  createDefaultSettings,
  createEmptyDatabase,
  DEFAULT_ADMIN_EMAIL,
  DEFAULT_EXAM_TYPES,
  doesRecordBelongToPeriod,
  getAllTeacherClasses,
  getStudentsForPeriod,
  getTeachersForPeriod,
  getTeacherSubjects,
  isNonTeachingSubjectLabel,
  makePeriodKey,
  makePeriodScopedId,
  normalizeDateToISO,
  normalizeEmailId,
  normalizeKopSurat,
  normalizePhotoInputUrl,
  normalizeSpecialClassMemberships,
  normalizeTeacherSubjectClasses,
  promoteClassName,
  resolveBaselinePeriod,
  resolvePeriodMasterConfig,
  toFirestoreSafeId,
} from '../utils/portalHelpers';
import { getRoleCapabilities, isSessionAdmin } from '../utils/rolePermissions';

const VALID_REPORT_SECTION_IDS: ReportSectionId[] = [
  'journal',
  'attendance',
  'attendance_monthly',
  'attendance_monitoring',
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
  };
}

function normalizeSignaturePosition(
  raw: Partial<SignaturePositionSettings> | undefined,
  fallback: SignaturePositionSettings
): SignaturePositionSettings {
  const legacySig = raw?.signatureSize;
  return {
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

        const isBootstrapAdmin = emailLower === DEFAULT_ADMIN_EMAIL;
        const userDocRef = doc(firestoreDb, 'users', firebaseUser.uid);

        try {
          const userSnap = await getDoc(userDocRef);
          if (!userSnap.exists()) {
            await setDoc(userDocRef, {
              uid: firebaseUser.uid,
              email: emailLower,
              displayName: firebaseUser.displayName || emailLower,
              role: isBootstrapAdmin ? 'Admin' : 'Pending',
              createdAt: serverTimestamp(),
              lastLoginAt: serverTimestamp(),
            });
          } else {
            const existingData = userSnap.data();
            await updateDoc(userDocRef, {
              uid: firebaseUser.uid,
              email: emailLower,
              displayName: firebaseUser.displayName || existingData.displayName || emailLower,
              role: isBootstrapAdmin ? 'Admin' : existingData.role || 'Pending',
              lastLoginAt: serverTimestamp(),
            });
          }
        } catch (err) {
          reportFirestoreError(err, OperationType.WRITE, `users/${firebaseUser.uid}`);
          setDataLoading(false);
          setAuthLoading(false);
          return;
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
              await setDoc(accountDocRef, payload);
            } else {
              await updateDoc(accountDocRef, {
                lastLogin: nowStr,
                serverUpdatedAt: serverTimestamp(),
              });
            }
          } catch (err) {
            reportFirestoreError(err, OperationType.UPDATE, `accounts/${emailLower}`);
          }
        }

        const resolvedRole = isBootstrapAdmin
          ? 'Admin'
          : accountRecord?.role || 'Guru Mapel';
        const isAdminUser = isBootstrapAdmin || resolvedRole === 'Admin';

        // Sync Admin credentials bi-directionally between Cloud Firestore (/credential_sync) and this Express server
        if (isAdminUser) {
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
          let settled = false;
          let resolveFn!: () => void;
          const promise = new Promise<void>((res) => {
            resolveFn = res;
          });
          const mark = () => {
            if (!settled) {
              settled = true;
              resolveFn();
            }
          };
          return { promise, mark };
        };

        const gSettings = makeInitialGate();
        const gAccounts = makeInitialGate();
        const gStudents = makeInitialGate();
        const gTeachers = makeInitialGate();
        const gSchedules = makeInitialGate();
        const gJournals = makeInitialGate();
        const gGrades = makeInitialGate();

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

        unsubsRef.current = [
          unsubSettings,
          unsubAccounts,
          unsubStudents,
          unsubTeachers,
          unsubSchedules,
          unsubJournals,
          unsubGrades,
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
          ]),
          new Promise<void>((resolve) => window.setTimeout(resolve, 6000)),
        ]);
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

      if (sessionCaps.canEditStudents) {
        const studentMap = new Map(cur.students.map((s) => [s.id, s]));
        (localDb.students || []).forEach((raw, idx) => {
          const clean = normalizeStudent(raw, idx);
          const existing = studentMap.get(clean.id);
          if (!existing) {
            ops.push({
              type: 'set',
              collectionName: 'students',
              docId: clean.id,
              data: { ...clean, serverCreatedAt: serverTimestamp(), serverUpdatedAt: serverTimestamp() },
            });
          } else if (JSON.stringify(clean) !== JSON.stringify(existing)) {
            ops.push({
              type: 'update',
              collectionName: 'students',
              docId: clean.id,
              data: { ...clean, serverUpdatedAt: serverTimestamp() },
            });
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
          if (!existing) {
            ops.push({
              type: 'set',
              collectionName: 'schedules',
              docId: clean.id,
              data: { ...clean, serverCreatedAt: serverTimestamp(), serverUpdatedAt: serverTimestamp() },
            });
          } else if (JSON.stringify(clean) !== JSON.stringify(existing)) {
            ops.push({
              type: 'update',
              collectionName: 'schedules',
              docId: clean.id,
              data: { ...clean, serverUpdatedAt: serverTimestamp() },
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

      if (sessionAdmin) {
        const localSet = localDb.settings ? normalizeSettings(localDb.settings) : null;
        const yearCandidates = [
          ...(localSet?.masterAcademicYears || []),
          localSet?.academicYear || '',
          ...localSchedules.map((s) => s.academicYear),
          ...localJournals.map((j) => j.academicYear),
          ...localGrades.map((g) => g.academicYear),
          ...cur.schedules.map((s) => s.academicYear),
          ...cur.journals.map((j) => j.academicYear),
          ...cur.grades.map((g) => g.academicYear),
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

        const [
          settingsSnap,
          accountsSnap,
          studentsSnap,
          teachersSnap,
          schedulesSnap,
          journalsSnap,
          gradesSnap,
        ] = await Promise.all([
          getDocFromServer(doc(firestoreDb, 'settings', 'global')),
          getDocsFromServer(collection(firestoreDb, 'accounts')),
          getDocsFromServer(collection(firestoreDb, 'students')),
          getDocsFromServer(collection(firestoreDb, 'teachers')),
          getDocsFromServer(collection(firestoreDb, 'schedules')),
          getDocsFromServer(collection(firestoreDb, 'journals')),
          getDocsFromServer(collection(firestoreDb, 'grades')),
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

        const emailLower = normalizeEmailId(latestCur.session.email);
        const currentAcc = nextAccounts.find((a) => normalizeEmailId(a.email) === emailLower);

        const freshDb: PortalDatabase = {
          students: nextStudents,
          teachers: nextTeachers,
          schedules: nextSchedules,
          accounts: nextAccounts,
          journals: nextJournals,
          grades: nextGrades,
          settings: finalSettings,
          session: {
            ...latestCur.session,
            userName: currentAcc?.name || latestCur.session.userName,
            userRole:
              emailLower === DEFAULT_ADMIN_EMAIL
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
  ]);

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

        const extraYears = addMissingAcademicYearsToMaster(
          mergedSettings.masterAcademicYears,
          [
            ...normalizedSchedules.map((s) => s.academicYear),
            ...normalizedJournals.map((j) => j.academicYear),
            ...normalizedGrades.map((g) => g.academicYear),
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

  // Journals
  const upsertJournal = useCallback(
    (entry: JournalEntry) => {
      const cur = dbRef.current;
      if (!getRoleCapabilities(cur.session.userRole, cur.session.email).canWriteJournals) {
        return;
      }
      const isAdminUser = isSessionAdmin(cur.session);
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

      const nextYears = addMissingAcademicYearsToMaster(cur.settings.masterAcademicYears, [
        cleanEntry.academicYear,
      ]);

      const nextDb: PortalDatabase = {
        ...cur,
        journals: existsLocally
          ? cur.journals.map((j) => (j.id === safeId ? cleanEntry : j))
          : [cleanEntry, ...cur.journals],
        settings: nextYears
          ? { ...cur.settings, masterAcademicYears: nextYears }
          : cur.settings,
      };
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
    [pushSnapshotToServer, reportFirestoreError, trackSyncWrite]
  );

  const importJournalsBatch = useCallback(
    (incoming: Omit<JournalEntry, 'id' | 'createdAt'>[]) => {
      const cur = dbRef.current;
      if (!getRoleCapabilities(cur.session.userRole, cur.session.email).canWriteJournals) {
        return 0;
      }
      const isAdminUser = isSessionAdmin(cur.session);
      const createdEntries: JournalEntry[] = [];
      const newClasses = new Set(cur.settings.masterClasses);
      const newSubjects = new Set(cur.settings.masterSubjects);
      const fallbackYear = cur.session.academicYear || cur.settings.academicYear || createDefaultSettings().academicYear;
      const fallbackSem: SemesterType = cur.session.semester || cur.settings.semester || 'Ganjil';

      incoming.forEach((item, idx) => {
        if (!item.topic.trim() || !item.className.trim()) return;
        newClasses.add(item.className);
        if (item.subject) newSubjects.add(item.subject);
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
        createdEntries.push(entry);
      });

      if (createdEntries.length === 0) return 0;

      const updatedClasses = Array.from(newClasses).slice(0, 100);
      const updatedSubjects = Array.from(newSubjects).slice(0, 100);
      const updatedYears = addMissingAcademicYearsToMaster(
        cur.settings.masterAcademicYears,
        createdEntries.map((e) => e.academicYear)
      );

      const nextDb: PortalDatabase = {
        ...cur,
        journals: [...createdEntries.reverse(), ...cur.journals],
        settings: {
          ...cur.settings,
          masterClasses: updatedClasses,
          masterSubjects: updatedSubjects,
          masterAcademicYears: updatedYears || cur.settings.masterAcademicYears,
        },
      };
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
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(err, OperationType.WRITE, 'journals');
        }
      });

      return createdEntries.length;
    },
    [pushSnapshotToServer, reportFirestoreError, trackSyncWrite]
  );

  const deleteJournals = useCallback(
    (ids: string[]) => {
      if (ids.length === 0) return;
      if (!getRoleCapabilities(dbRef.current.session.userRole, dbRef.current.session.email).canWriteJournals) {
        return;
      }
      const idSet = new Set(ids);
      const nextDb: PortalDatabase = {
        ...dbRef.current,
        journals: dbRef.current.journals.filter((j) => !idSet.has(j.id)),
      };
      setDb(nextDb);

      if (authModeRef.current === 'credentials') {
        void trackSyncWrite(() => pushSnapshotToServer(nextDb), false);
        return;
      }

      const ops: BatchWriteOp[] = ids.map((id) => ({
        type: 'delete',
        collectionName: 'journals',
        docId: id,
      }));
      void trackSyncWrite(async () => {
        try {
          await commitBatchChunked(ops);
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(err, OperationType.DELETE, 'journals');
        }
      });
    },
    [pushSnapshotToServer, reportFirestoreError, trackSyncWrite]
  );

  const batchUpdateJournals = useCallback(
    (updatedJournals: JournalEntry[]) => {
      if (updatedJournals.length === 0) return;
      const cur = dbRef.current;
      if (!getRoleCapabilities(cur.session.userRole, cur.session.email).canWriteJournals) {
        return;
      }
      const existingMap = new Map(cur.journals.map((j) => [j.id, j]));
      const fallbackYear = cur.session.academicYear || cur.settings.academicYear || '2025/2026';
      const fallbackSem: SemesterType = cur.session.semester || cur.settings.semester || 'Ganjil';
      const sanitized = updatedJournals.map((j, idx) => {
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
      });
      const map = new Map(sanitized.map((j) => [j.id, j]));
      const nextDb: PortalDatabase = {
        ...cur,
        journals: cur.journals.map((j) => map.get(j.id) ?? j),
      };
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
          await commitBatchChunked(ops);
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(err, OperationType.UPDATE, 'journals');
        }
      });
    },
    [pushSnapshotToServer, reportFirestoreError, trackSyncWrite]
  );

  // Schedules
  const upsertSchedule = useCallback(
    (item: TeachingSchedule) => {
      const cur = dbRef.current;
      if (!getRoleCapabilities(cur.session.userRole, cur.session.email).canManageSchedules) {
        return;
      }
      const isAdminUser = isSessionAdmin(cur.session);
      const safeId = toFirestoreSafeId(item.id);
      const existing = cur.schedules.find((s) => s.id === safeId);
      const existsLocally = Boolean(existing);
      const fallbackYear = cur.session.academicYear || cur.settings.academicYear || createDefaultSettings().academicYear;
      const fallbackSem: SemesterType = cur.session.semester || cur.settings.semester || 'Ganjil';
      const cleanItem = normalizeSchedule(
        {
          ...item,
          id: safeId,
          academicYear: item.academicYear || existing?.academicYear || fallbackYear,
          semester: item.semester || existing?.semester || fallbackSem,
        },
        0,
        fallbackYear
      );

      const baseline = resolveBaselinePeriod(cur.settings);
      const targetMaster = resolvePeriodMasterConfig(
        cur.settings,
        cleanItem.academicYear,
        cleanItem.semester
      );
      const nextYears = addMissingAcademicYearsToMaster(cur.settings.masterAcademicYears, [
        cleanItem.academicYear,
      ]);
      const nextClasses = addMissingClassesToMaster(targetMaster.masterClasses, [
        cleanItem.className,
      ]);
      const nextSubjects = addMissingSubjectsToMaster(targetMaster.masterSubjects, [
        cleanItem.subject,
      ]);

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

      const hasSettingsUpdate = Boolean(nextYears || nextClasses || nextSubjects);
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

      const nextDb: PortalDatabase = {
        ...cur,
        schedules: existsLocally
          ? cur.schedules.map((s) => (s.id === safeId ? cleanItem : s))
          : [...cur.schedules, cleanItem],
        teachers: nextTeachers,
        settings: patchedSettings,
      };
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
    [pushSnapshotToServer, reportFirestoreError, trackSyncWrite]
  );

  const importSchedulesBatch = useCallback(
    (incoming: Omit<TeachingSchedule, 'id'>[]) => {
      const cur = dbRef.current;
      if (!getRoleCapabilities(cur.session.userRole, cur.session.email).canManageSchedules) {
        return 0;
      }
      const isAdminUser = isSessionAdmin(cur.session);
      const ops: BatchWriteOp[] = [];
      const created: TeachingSchedule[] = [];
      const fallbackYear = cur.session.academicYear || cur.settings.academicYear || createDefaultSettings().academicYear;
      const fallbackSem: SemesterType = cur.session.semester || cur.settings.semester || 'Ganjil';
      incoming.forEach((item, idx) => {
        if (!item.className.trim() || !item.subject.trim()) return;
        const id = `sch-${Date.now()}-${idx}-${Math.random().toString(36).slice(2, 6)}`;
        const record = normalizeSchedule(
          {
            ...item,
            id,
            academicYear: item.academicYear || fallbackYear,
            semester: item.semester === 'Genap' ? 'Genap' : item.semester === 'Ganjil' ? 'Ganjil' : fallbackSem,
          },
          idx,
          fallbackYear
        );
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
      const updatedYears = addMissingAcademicYearsToMaster(
        cur.settings.masterAcademicYears,
        created.map((s) => s.academicYear)
      );

      let workingSettings: SystemSettings = {
        ...cur.settings,
        ...(updatedYears ? { masterAcademicYears: updatedYears } : {}),
      };
      let hasMasterPeriodUpdate = Boolean(updatedYears);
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

      const patchedSettings = hasMasterPeriodUpdate ? workingSettings : cur.settings;

      const nextDb: PortalDatabase = {
        ...cur,
        schedules: [...cur.schedules, ...created],
        teachers: nextTeachers,
        settings: patchedSettings,
      };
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
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(err, OperationType.WRITE, 'schedules');
        }
      });
      return created.length;
    },
    [pushSnapshotToServer, reportFirestoreError, trackSyncWrite]
  );

  const deleteSchedules = useCallback(
    (ids: string[]) => {
      if (ids.length === 0) return;
      if (!getRoleCapabilities(dbRef.current.session.userRole, dbRef.current.session.email).canManageSchedules) {
        return;
      }
      const idSet = new Set(ids);
      const nextDb: PortalDatabase = {
        ...dbRef.current,
        schedules: dbRef.current.schedules.filter((s) => !idSet.has(s.id)),
      };
      setDb(nextDb);

      if (authModeRef.current === 'credentials') {
        void trackSyncWrite(() => pushSnapshotToServer(nextDb), false);
        return;
      }

      const ops: BatchWriteOp[] = ids.map((id) => ({
        type: 'delete',
        collectionName: 'schedules',
        docId: id,
      }));
      void trackSyncWrite(async () => {
        try {
          await commitBatchChunked(ops);
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(err, OperationType.DELETE, 'schedules');
        }
      });
    },
    [pushSnapshotToServer, reportFirestoreError, trackSyncWrite]
  );

  const deleteSchedule = useCallback(
    (id: string) => {
      if (!getRoleCapabilities(dbRef.current.session.userRole, dbRef.current.session.email).canManageSchedules) {
        return;
      }
      const nextDb: PortalDatabase = {
        ...dbRef.current,
        schedules: dbRef.current.schedules.filter((s) => s.id !== id),
      };
      setDb(nextDb);

      if (authModeRef.current === 'credentials') {
        void trackSyncWrite(() => pushSnapshotToServer(nextDb), false);
        return;
      }

      void trackSyncWrite(async () => {
        try {
          await deleteDoc(doc(firestoreDb, 'schedules', id));
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(err, OperationType.DELETE, `schedules/${id}`);
        }
      });
    },
    [pushSnapshotToServer, reportFirestoreError, trackSyncWrite]
  );

  // Grades
  const upsertGradesBatch = useCallback(
    (entries: GradeEntry[]) => {
      if (entries.length === 0) return;
      const cur = dbRef.current;
      if (!getRoleCapabilities(cur.session.userRole, cur.session.email).canWriteGrades) {
        return;
      }
      const isAdminUser = isSessionAdmin(cur.session);
      const fallbackYear = cur.session.academicYear || cur.settings.academicYear || createDefaultSettings().academicYear;
      const fallbackSem: SemesterType = cur.session.semester || cur.settings.semester || 'Ganjil';
      const sanitizedEntries = entries.map((entry, idx) => {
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
      });

      const updatedYears = addMissingAcademicYearsToMaster(
        cur.settings.masterAcademicYears,
        sanitizedEntries.map((g) => g.academicYear)
      );

      const map = new Map(cur.grades.map((g) => [g.id, g]));
      sanitizedEntries.forEach((entry) => map.set(entry.id, entry));
      const nextDb: PortalDatabase = {
        ...cur,
        grades: Array.from(map.values()),
        settings: updatedYears
          ? { ...cur.settings, masterAcademicYears: updatedYears }
          : cur.settings,
      };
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
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(err, OperationType.WRITE, 'grades');
        }
      });
    },
    [pushSnapshotToServer, reportFirestoreError, trackSyncWrite]
  );

  const deleteGradesForStudents = useCallback(
    (studentIds: string[], className: string, subject: string) => {
      if (!getRoleCapabilities(dbRef.current.session.userRole, dbRef.current.session.email).canWriteGrades) {
        return;
      }
      const stSet = new Set(studentIds);
      const { academicYear, semester } = dbRef.current.session;
      const toDelete = dbRef.current.grades.filter(
        (g) =>
          stSet.has(g.studentId) &&
          g.className === className &&
          g.subject === subject &&
          g.academicYear === academicYear &&
          g.semester === semester
      );
      if (toDelete.length === 0) return;

      const deleteIdSet = new Set(toDelete.map((g) => g.id));
      const nextDb: PortalDatabase = {
        ...dbRef.current,
        grades: dbRef.current.grades.filter((g) => !deleteIdSet.has(g.id)),
      };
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
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(err, OperationType.DELETE, 'grades');
        }
      });
    },
    [pushSnapshotToServer, reportFirestoreError, trackSyncWrite]
  );

  // Students
  const upsertStudent = useCallback(
    (student: Student) => {
      const cur = dbRef.current;
      if (!getRoleCapabilities(cur.session.userRole, cur.session.email).canEditStudents) {
        return;
      }
      const isAdminUser = isSessionAdmin(cur.session);
      const activeYear = (cur.session.academicYear || cur.settings.academicYear).trim();
      const activeSem: SemesterType = cur.session.semester === 'Genap' ? 'Genap' : 'Ganjil';
      const existingMatch = cur.students.find((s) => s.id === toFirestoreSafeId(student.id));
      const existsLocally = Boolean(existingMatch);
      const targetYear = (student.academicYear || existingMatch?.academicYear || activeYear).trim();
      const targetSem: SemesterType =
        student.semester || existingMatch?.semester || activeSem;
      const safeId = existsLocally
        ? existingMatch!.id
        : makePeriodScopedId('st', targetYear, targetSem, student.id);
      const cleanStudent = normalizeStudent({
        ...student,
        id: safeId,
        academicYear: targetYear,
        semester: targetSem,
      });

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

      const nextDb: PortalDatabase = {
        ...cur,
        students: existsLocally
          ? cur.students.map((s) => (s.id === safeId ? cleanStudent : s))
          : [...cur.students, cleanStudent],
        settings: nextSettings,
      };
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
    [pushSnapshotToServer, reportFirestoreError, trackSyncWrite]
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

      const nextDb: PortalDatabase = {
        ...cur,
        students: nextStudents,
        settings: nextSettings,
      };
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
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(err, OperationType.WRITE, 'students');
        }
      });

      return { added, updated };
    },
    [pushSnapshotToServer, reportFirestoreError, trackSyncWrite]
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

      const nextDb: PortalDatabase = {
        ...cur,
        students: cur.students.filter((s) => s.id !== studentId),
        grades: cur.grades.filter((g) => g.studentId !== studentId),
        settings: nextSettings,
      };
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
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(err, OperationType.DELETE, `students/${studentId}`);
        }
      });
    },
    [pushSnapshotToServer, reportFirestoreError, trackSyncWrite]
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

      const nextDb: PortalDatabase = {
        ...cur,
        students: cur.students.filter((s) => !idSet.has(s.id)),
        grades: cur.grades.filter((g) => !idSet.has(g.studentId)),
        settings: nextSettings,
      };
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
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(err, OperationType.DELETE, 'students');
        }
      });
    },
    [pushSnapshotToServer, reportFirestoreError, trackSyncWrite]
  );

  // Teachers
  const upsertTeacher = useCallback(
    (teacher: Teacher) => {
      const cur = dbRef.current;
      if (!isSessionAdmin(cur.session)) return;
      const activeYear = (cur.session.academicYear || cur.settings.academicYear).trim();
      const activeSem: SemesterType = cur.session.semester === 'Genap' ? 'Genap' : 'Ganjil';
      const baseline = resolveBaselinePeriod(cur.settings);
      const oldTeacher = cur.teachers.find((t) => t.id === toFirestoreSafeId(teacher.id));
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

      const periodCfg = resolvePeriodMasterConfig(cur.settings, targetYear, targetSem);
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
        ? cur.schedules.map((s) => {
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
        : cur.schedules;

      const updatedStudents: Student[] = [];
      const nextStudents = nameRenamed
        ? cur.students.map((st) => {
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
        : cur.students;

      const settingsTeacherRenamed =
        nameRenamed && cur.settings.teacherName.trim().toLowerCase() === oldNameLower;
      const settingsPrincipalRenamed =
        nameRenamed && cur.settings.principalName.trim().toLowerCase() === oldNameLower;

      const isBootstrap =
        normalizeEmailId(cur.session.email) === DEFAULT_ADMIN_EMAIL;
      const isAdminSession =
        authModeRef.current === 'credentials' ||
        isBootstrap ||
        cur.session.userRole === 'Admin';

      let nextAccounts = cur.accounts;
      let syncedAccount: UserAccount | null = null;
      const accIdx = findMatchingAccountIndexForTeacher(cur.accounts, cleanTeacher);
      if (accIdx >= 0 && isAdminSession) {
        const targetAcc = cur.accounts[accIdx];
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
          nextAccounts = cur.accounts.map((a, idx) =>
            idx === accIdx ? syncedAccount! : a
          );
        }
      }

      const isCurrentAccountSynced =
        syncedAccount &&
        normalizeEmailId(cur.session.accountId || cur.session.email) ===
          normalizeEmailId(syncedAccount.email || syncedAccount.id);

      const hasSettingsChanges = Boolean(
        updatedMasterSubjects ||
          updatedMasterClasses ||
          settingsTeacherRenamed ||
          settingsPrincipalRenamed
      );

      let nextSettings = cur.settings;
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

      const nextDb: PortalDatabase = {
        ...cur,
        teachers: existsLocally
          ? cur.teachers.map((t) => (t.id === safeId ? cleanTeacher : t))
          : [...cur.teachers, cleanTeacher],
        schedules: nextSchedules,
        students: nextStudents,
        accounts: nextAccounts,
        settings: nextSettings,
        session: isCurrentAccountSynced && syncedAccount
          ? {
              ...cur.session,
              userName: syncedAccount.name,
              userRole: isBootstrap ? 'Admin' : syncedAccount.role,
            }
          : cur.session,
      };
      setDb(nextDb);

      if (authModeRef.current === 'credentials') {
        void trackSyncWrite(() => pushSnapshotToServer(nextDb), false);
        return;
      }

      void trackSyncWrite(async () => {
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
          if (batchOps.length > 0) {
            await commitBatchChunked(batchOps);
          }
          if (syncedAccount) {
            await upsertDocSafe(
              'accounts',
              syncedAccount.id,
              syncedAccount as unknown as Record<string, unknown>
            );
          }
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(
            err,
            existsLocally ? OperationType.UPDATE : OperationType.CREATE,
            `teachers/${safeId}`
          );
        }
      });
    },
    [pushSnapshotToServer, reportFirestoreError, trackSyncWrite]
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

      const nextDb: PortalDatabase = {
        ...cur,
        teachers: nextTeachers,
        settings: nextSettings,
      };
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
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(err, OperationType.UPDATE, 'teachers');
        }
      });
    },
    [pushSnapshotToServer, reportFirestoreError, trackSyncWrite]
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

      const nextDb: PortalDatabase = {
        ...cur,
        teachers: next,
        settings: nextSettings,
      };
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
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(err, OperationType.WRITE, 'teachers');
        }
      });

      return { added, updated };
    },
    [pushSnapshotToServer, reportFirestoreError, trackSyncWrite]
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

      const nextDb: PortalDatabase = {
        ...cur,
        teachers: cur.teachers.filter((t) => t.id !== teacherId),
        settings: clearSelectedPreset
          ? { ...cur.settings, reportPrintPreferences: nextPrefs }
          : cur.settings,
      };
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
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(err, OperationType.DELETE, `teachers/${teacherId}`);
        }
      });
    },
    [pushSnapshotToServer, reportFirestoreError, trackSyncWrite]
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

      const nextDb: PortalDatabase = {
        ...cur,
        teachers: cur.teachers.filter((t) => !idSet.has(t.id)),
        settings: clearSelectedPreset
          ? { ...cur.settings, reportPrintPreferences: nextPrefs }
          : cur.settings,
      };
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
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(err, OperationType.DELETE, 'teachers');
        }
      });
    },
    [pushSnapshotToServer, reportFirestoreError, trackSyncWrite]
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

    const nextDb: PortalDatabase = {
      ...cur,
      teachers: [...otherTeachers, ...periodTeachers],
      settings: nextSettings,
    };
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
        await pushSnapshotToServer(nextDb, true);
      } catch (err) {
        reportFirestoreError(err, OperationType.WRITE, 'teachers');
      }
    });

    return { added, updated, scheduleLinks };
  }, [pushSnapshotToServer, reportFirestoreError, trackSyncWrite]);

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

      const nextDb: PortalDatabase = {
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
          await pushSnapshotToServer(nextDb, true);
          return { ok: true };
        } catch (err) {
          reportFirestoreError(err, OperationType.WRITE, `accounts/${emailLower}`);
          return { ok: false, error: 'Gagal menyimpan akun ke database.' };
        }
      });
    },
    [getActiveBearerToken, pushSnapshotToServer, reportFirestoreError, syncAdminCredentialsWithCloud, trackSyncWrite]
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

      const nextDb: PortalDatabase = {
        ...dbRef.current,
        teachers: nextTeachers,
        accounts: next,
      };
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
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(err, OperationType.WRITE, 'accounts');
        }
      });

      return { added, updated };
    },
    [pushSnapshotToServer, reportFirestoreError, trackSyncWrite]
  );

  const deleteAccount = useCallback(
    (accountId: string) => {
      if (!isSessionAdmin(dbRef.current.session)) return;
      const normalized = normalizeEmailId(accountId);
      if (normalized === DEFAULT_ADMIN_EMAIL) return;
      const nextDb: PortalDatabase = {
        ...dbRef.current,
        accounts: dbRef.current.accounts.filter((a) => a.id !== accountId),
      };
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
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(err, OperationType.DELETE, `accounts/${accountId}`);
        }
      });
    },
    [getActiveBearerToken, pushSnapshotToServer, reportFirestoreError, trackSyncWrite]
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

      const nextDb: PortalDatabase = {
        ...dbRef.current,
        accounts: dbRef.current.accounts.filter((a) => !delSet.has(a.id)),
      };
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
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(err, OperationType.DELETE, 'accounts');
        }
      });
    },
    [getActiveBearerToken, pushSnapshotToServer, reportFirestoreError, trackSyncWrite]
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

      const nextDb: PortalDatabase = {
        ...dbRef.current,
        settings: finalSettings,
        session: {
          ...dbRef.current.session,
          academicYear: finalSettings.academicYear,
          semester: finalSettings.semester,
        },
      };
      setDb(nextDb);

      if (authModeRef.current === 'credentials') {
        void trackSyncWrite(() => pushSnapshotToServer(nextDb), false);
        return;
      }

      void trackSyncWrite(async () => {
        try {
          await upsertDocSafe('settings', 'global', finalSettings as unknown as Record<string, unknown>);
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(err, OperationType.UPDATE, 'settings/global');
        }
      });
    },
    [pushSnapshotToServer, reportFirestoreError, trackSyncWrite]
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

      const nextDb: PortalDatabase = {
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
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(err, OperationType.WRITE, 'pullDataBetweenPeriods');
        }
      });

      return result;
    },
    [pushSnapshotToServer, reportFirestoreError, trackSyncWrite]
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

      const stIdSet = new Set(delStudents.map((s) => s.id));
      const tchIdSet = new Set(delTeachers.map((t) => t.id));
      const schIdSet = new Set(delSchedules.map((s) => s.id));
      const jrnIdSet = new Set(delJournals.map((j) => j.id));
      const grdIdSet = new Set(delGrades.map((g) => g.id));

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

      const nextDb: PortalDatabase = {
        ...cur,
        students: cur.students.filter((s) => !stIdSet.has(s.id)),
        teachers: cur.teachers.filter((t) => !tchIdSet.has(t.id)),
        schedules: cur.schedules.filter((s) => !schIdSet.has(s.id)),
        journals: cur.journals.filter((j) => !jrnIdSet.has(j.id)),
        grades: cur.grades.filter((g) => !grdIdSet.has(g.id)),
        settings: nextSettings,
      };
      setDb(nextDb);

      const deletedCount =
        delStudents.length +
        delTeachers.length +
        delSchedules.length +
        delJournals.length +
        delGrades.length;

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
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(err, OperationType.DELETE, 'clearPeriodData');
        }
      });

      return { deletedCount };
    },
    [pushSnapshotToServer, reportFirestoreError, trackSyncWrite]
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
      const allYears = addMissingAcademicYearsToMaster(baseSettings.masterAcademicYears, [
        ...schedules.map((s) => s.academicYear),
        ...journals.map((j) => j.academicYear),
        ...grades.map((g) => g.academicYear),
      ]);
      const mergedSettings = allYears
        ? { ...baseSettings, masterAcademicYears: allYears }
        : baseSettings;
      const incomingAccounts = Array.isArray(incoming.accounts)
        ? incoming.accounts
            .filter((a) => a.email && a.email.includes('@'))
            .map((a) => normalizeAccount(a, mergedSettings.defaultSchoolStampImage))
        : [];

      const nextDb: PortalDatabase = {
        ...dbRef.current,
        students,
        teachers,
        schedules,
        journals,
        grades,
        accounts: incomingAccounts.length > 0 ? incomingAccounts : dbRef.current.accounts,
        settings: mergedSettings,
        session: {
          ...dbRef.current.session,
          academicYear: mergedSettings.academicYear,
          semester: mergedSettings.semester,
        },
      };
      setDb(nextDb);

      if (authModeRef.current === 'credentials') {
        void trackSyncWrite(() => pushSnapshotToServer(nextDb), false);
        return;
      }

      void trackSyncWrite(async () => {
        try {
          const ops: BatchWriteOp[] = [];
          const colNames = ['students', 'teachers', 'schedules', 'journals', 'grades'] as const;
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
          await pushSnapshotToServer(nextDb, true);
        } catch (err) {
          reportFirestoreError(err, OperationType.WRITE, 'restoreDatabase');
        }
      });
    },
    [pushSnapshotToServer, reportFirestoreError, trackSyncWrite]
  );

  const resetAllData = useCallback(() => {
    if (!isSessionAdmin(dbRef.current.session)) return;
    const cleanSettings = createDefaultSettings();
    const nextDb: PortalDatabase = {
      ...dbRef.current,
      students: [],
      teachers: [],
      schedules: [],
      journals: [],
      grades: [],
      settings: cleanSettings,
      session: {
        ...dbRef.current.session,
        academicYear: cleanSettings.academicYear,
        semester: cleanSettings.semester,
      },
    };
    setDb(nextDb);

    if (authModeRef.current === 'credentials') {
      void trackSyncWrite(() => pushSnapshotToServer(nextDb), false);
      return;
    }

    void trackSyncWrite(async () => {
      try {
        const ops: BatchWriteOp[] = [];
        const colNames = ['students', 'teachers', 'schedules', 'journals', 'grades'] as const;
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
        await pushSnapshotToServer(nextDb, true);
      } catch (err) {
        reportFirestoreError(err, OperationType.WRITE, 'resetAllData');
      }
    });
  }, [pushSnapshotToServer, reportFirestoreError, trackSyncWrite]);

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
    deleteJournals,
    batchUpdateJournals,
    upsertSchedule,
    importSchedulesBatch,
    deleteSchedule,
    deleteSchedules,
    upsertGradesBatch,
    deleteGradesForStudents,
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
    restoreDatabase,
    resetAllData,
  };
}
