import {
  AccountRole,
  MenuId,
  PortalDatabase,
  ReportPrintPreferences,
  ReportSectionId,
  SessionState,
  Student,
  Teacher,
  TeachingSchedule,
  UserAccount,
} from '../types';
import {
  areClassNamesEquivalent,
  compareClassNames,
  DEFAULT_ADMIN_EMAIL,
  getAllTeacherClasses,
  getEffectiveSettingsForPeriod,
  getStudentsForClass,
  getStudentsForPeriod,
  getTeacherClassesForSubject,
  getTeachersForPeriod,
  getTeacherSubjects,
  isNonTeachingSubjectLabel,
  normalizeEmailId,
} from './portalHelpers';

export interface RoleCapabilities {
  role: AccountRole;
  isAdmin: boolean;
  isPrincipal: boolean;
  isGuruMapel: boolean;
  isWaliKelas: boolean;
  isGuruBk: boolean;
  isReadOnlyMonitor: boolean;
  allowedMenus: MenuId[];
  allowedReportTypes: ReportSectionId[];
  canWriteJournals: boolean;
  canManageSchedules: boolean;
  canWriteGrades: boolean;
  canEditStudents: boolean;
  canDeleteStudents: boolean;
  canManageSpecialClasses: boolean;
  canManageTeachers: boolean;
  canManageAccounts: boolean;
  canManageSettings: boolean;
  canSwitchGlobalPeriod: boolean;
  badgeClass: string;
  roleTitle: string;
  roleDescription: string;
}

export interface UserRoleScope {
  caps: RoleCapabilities;
  matchedTeacher: Teacher | null;
  matchedAccount: UserAccount | null;
  assignedSubjects: string[];
  assignedClasses: string[];
  homeroomClasses: string[];
  counselingClasses: string[];
  counselingStudentIds: Set<string>;
  allowedClasses: string[] | null;
  allowedSubjects: string[] | null;
  canWriteGradeFor: (cls: string, subject: string) => boolean;
  canWriteJournalFor: (cls: string, subject: string) => boolean;
  canEditStudentRecord: (st: Student) => boolean;
  isOwnSchedule: (sch: TeachingSchedule) => boolean;
  scopeSummary: string;
  emptyScopeNotice: string | null;
}

const ALL_MENUS: MenuId[] = [
  'dashboard',
  'journal',
  'schedule',
  'grades',
  'students',
  'teachers',
  'reports',
  'accounts',
  'settings',
];

const ALL_REPORT_TYPES: ReportSectionId[] = [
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

export function isSessionAdmin(session?: SessionState | null): boolean {
  if (!session || !session.isLoggedIn) return false;
  const emailLower = normalizeEmailId(session.email || session.accountId || '');
  if (emailLower === DEFAULT_ADMIN_EMAIL) return true;
  return session.userRole === 'Admin';
}

export function getEffectiveRole(session?: SessionState | null): AccountRole {
  if (!session) return 'Guru Mapel';
  const emailLower = normalizeEmailId(session.email || session.accountId || '');
  if (emailLower === DEFAULT_ADMIN_EMAIL) return 'Admin';
  return session.userRole || 'Guru Mapel';
}

export function getRoleCapabilities(
  roleInput?: AccountRole,
  email?: string
): RoleCapabilities {
  const emailLower = normalizeEmailId(email || '');
  const role: AccountRole =
    emailLower === DEFAULT_ADMIN_EMAIL ? 'Admin' : roleInput || 'Guru Mapel';

  switch (role) {
    case 'Admin':
      return {
        role: 'Admin',
        isAdmin: true,
        isPrincipal: false,
        isGuruMapel: false,
        isWaliKelas: false,
        isGuruBk: false,
        isReadOnlyMonitor: false,
        allowedMenus: ALL_MENUS,
        allowedReportTypes: ALL_REPORT_TYPES,
        canWriteJournals: true,
        canManageSchedules: true,
        canWriteGrades: true,
        canEditStudents: true,
        canDeleteStudents: true,
        canManageSpecialClasses: true,
        canManageTeachers: true,
        canManageAccounts: true,
        canManageSettings: true,
        canSwitchGlobalPeriod: true,
        badgeClass: 'bg-indigo-500/20 text-indigo-200 border-indigo-400/40',
        roleTitle: 'Administrator Sistem',
        roleDescription: 'Akses penuh seluruh data master, akademik, akun, dan pengaturan sekolah.',
      };

    case 'Kepala Sekolah':
      return {
        role: 'Kepala Sekolah',
        isAdmin: false,
        isPrincipal: true,
        isGuruMapel: false,
        isWaliKelas: false,
        isGuruBk: false,
        isReadOnlyMonitor: true,
        allowedMenus: [
          'dashboard',
          'journal',
          'schedule',
          'grades',
          'students',
          'teachers',
          'reports',
        ],
        allowedReportTypes: ALL_REPORT_TYPES,
        canWriteJournals: false,
        canManageSchedules: false,
        canWriteGrades: false,
        canEditStudents: false,
        canDeleteStudents: false,
        canManageSpecialClasses: false,
        canManageTeachers: false,
        canManageAccounts: false,
        canManageSettings: false,
        canSwitchGlobalPeriod: false,
        badgeClass: 'bg-amber-500/20 text-amber-200 border-amber-400/40',
        roleTitle: 'Supervisi Pimpinan (Baca-Saja)',
        roleDescription:
          'Pemantauan menyeluruh KBM, kinerja guru, nilai, presensi & cetak laporan resmi.',
      };

    case 'Wali Kelas':
      return {
        role: 'Wali Kelas',
        isAdmin: false,
        isPrincipal: false,
        isGuruMapel: false,
        isWaliKelas: true,
        isGuruBk: false,
        isReadOnlyMonitor: false,
        allowedMenus: ['dashboard', 'journal', 'schedule', 'grades', 'students', 'reports'],
        allowedReportTypes: [
          'journal',
          'attendance',
          'attendance_monthly',
          'attendance_monitoring',
          'grades_daily',
          'grades',
          'grades_remedial',
          'grades_leger',
          'students_roster',
          'charts',
        ],
        canWriteJournals: true,
        canManageSchedules: false,
        canWriteGrades: true,
        canEditStudents: true,
        canDeleteStudents: false,
        canManageSpecialClasses: false,
        canManageTeachers: false,
        canManageAccounts: false,
        canManageSettings: false,
        canSwitchGlobalPeriod: false,
        badgeClass: 'bg-emerald-500/20 text-emerald-200 border-emerald-400/40',
        roleTitle: 'Wali Kelas & Pembina Rombel',
        roleDescription:
          'Kelola siswa binaan, pantau presensi & leger nilai kelas perwalian.',
      };

    case 'Guru BK':
      return {
        role: 'Guru BK',
        isAdmin: false,
        isPrincipal: false,
        isGuruMapel: false,
        isWaliKelas: false,
        isGuruBk: true,
        isReadOnlyMonitor: false,
        allowedMenus: ['dashboard', 'journal', 'schedule', 'students', 'reports'],
        allowedReportTypes: [
          'attendance_monitoring',
          'attendance_monthly',
          'attendance',
          'journal',
          'students_roster',
          'charts',
        ],
        canWriteJournals: true,
        canManageSchedules: false,
        canWriteGrades: false,
        canEditStudents: true,
        canDeleteStudents: false,
        canManageSpecialClasses: false,
        canManageTeachers: false,
        canManageAccounts: false,
        canManageSettings: false,
        canSwitchGlobalPeriod: false,
        badgeClass: 'bg-rose-500/20 text-rose-200 border-rose-400/40',
        roleTitle: 'Bimbingan & Konseling',
        roleDescription:
          'Monitoring S/I/A/D, layanan konseling, pembinaan siswa & laporan kehadiran.',
      };

    case 'Guru Mapel':
    default:
      return {
        role: 'Guru Mapel',
        isAdmin: false,
        isPrincipal: false,
        isGuruMapel: true,
        isWaliKelas: false,
        isGuruBk: false,
        isReadOnlyMonitor: false,
        allowedMenus: ['dashboard', 'journal', 'schedule', 'grades', 'reports'],
        allowedReportTypes: [
          'journal',
          'attendance',
          'attendance_monthly',
          'attendance_monitoring',
          'grades_daily',
          'grades',
          'grades_remedial',
          'charts',
        ],
        canWriteJournals: true,
        canManageSchedules: true,
        canWriteGrades: true,
        canEditStudents: false,
        canDeleteStudents: false,
        canManageSpecialClasses: false,
        canManageTeachers: false,
        canManageAccounts: false,
        canManageSettings: false,
        canSwitchGlobalPeriod: false,
        badgeClass: 'bg-sky-500/20 text-sky-200 border-sky-400/40',
        roleTitle: 'Guru Mata Pelajaran',
        roleDescription:
          'Kelola jadwal mengajar, jurnal, presensi & nilai pada mapel dan kelas yang diampu.',
      };
  }
}

export function findTeacherForSession(
  teachers: Teacher[],
  session: SessionState,
  matchedAccount?: UserAccount | null
): Teacher | null {
  const emailLower = normalizeEmailId(session.email || session.accountId || '');
  const accNipLower = (matchedAccount?.nip || '').trim().toLowerCase();
  const nameCandidates = new Set(
    [session.userName, matchedAccount?.name]
      .map((n) => (n || '').trim().toLowerCase())
      .filter(Boolean)
  );

  if (emailLower) {
    const byEmail = teachers.find(
      (t) => normalizeEmailId(t.email || '') === emailLower
    );
    if (byEmail) return byEmail;
  }
  if (accNipLower) {
    const byNip = teachers.find(
      (t) => (t.nip || '').trim().toLowerCase() === accNipLower
    );
    if (byNip) return byNip;
  }
  if (nameCandidates.size > 0) {
    const byName = teachers.find((t) =>
      nameCandidates.has((t.name || '').trim().toLowerCase())
    );
    if (byName) return byName;
  }
  return null;
}

export function resolveUserRoleScope(db: PortalDatabase): UserRoleScope {
  const { session, accounts, schedules } = db;
  const targetYear = (session.academicYear || db.settings.academicYear || '').trim();
  const targetSem = session.semester === 'Genap' ? 'Genap' : db.settings.semester === 'Genap' ? 'Genap' : 'Ganjil';
  const settings = getEffectiveSettingsForPeriod(db.settings, targetYear, targetSem);
  const teachers = getTeachersForPeriod(db.teachers, db.settings, targetYear, targetSem);
  const students = getStudentsForPeriod(db.students, db.settings, targetYear, targetSem);
  const caps = getRoleCapabilities(session.userRole, session.email);
  const emailLower = normalizeEmailId(session.email || session.accountId || '');

  const matchedAccount =
    accounts.find(
      (a) =>
        (session.accountId && a.id === session.accountId) ||
        (emailLower && normalizeEmailId(a.email) === emailLower)
    ) ?? null;

  const matchedTeacher = findTeacherForSession(teachers, session, matchedAccount);

  const userNamesLower = new Set(
    [session.userName, matchedAccount?.name, matchedTeacher?.name]
      .map((n) => (n || '').trim().toLowerCase())
      .filter(Boolean)
  );

  const periodSchedules = schedules.filter(
    (s) =>
      s.academicYear === targetYear &&
      s.semester === targetSem &&
      userNamesLower.has((s.teacherName || '').trim().toLowerCase())
  );

  const subjectSet = new Set<string>();
  const assignedSubjects: string[] = [];
  const pushSubject = (val: string) => {
    const clean = val.trim();
    if (!clean || isNonTeachingSubjectLabel(clean)) return;
    const lower = clean.toLowerCase();
    if (subjectSet.has(lower)) return;
    subjectSet.add(lower);
    assignedSubjects.push(clean);
  };

  if (matchedTeacher) {
    getTeacherSubjects(matchedTeacher).forEach(pushSubject);
  }
  periodSchedules.forEach((sc) => pushSubject(sc.subject));

  const assignedClassSet = new Set<string>();
  if (matchedTeacher) {
    getAllTeacherClasses(matchedTeacher).forEach((c) => {
      if (c.trim()) assignedClassSet.add(c.trim());
    });
  }
  periodSchedules.forEach((sc) => {
    if (sc.className.trim()) assignedClassSet.add(sc.className.trim());
  });
  const assignedClasses = Array.from(assignedClassSet).sort(compareClassNames);

  // Homeroom classes from students where homeroomTeacher matches user
  const homeroomClassSet = new Set<string>();
  students.forEach((st) => {
    if (
      st.className.trim() &&
      userNamesLower.has((st.homeroomTeacher || '').trim().toLowerCase())
    ) {
      homeroomClassSet.add(st.className.trim());
    }
  });
  const homeroomClasses = Array.from(homeroomClassSet).sort(compareClassNames);

  // Counseling students & classes for Guru BK
  const counselingStudentIds = new Set<string>();
  const counselingClassSet = new Set<string>();
  students.forEach((st) => {
    if (userNamesLower.has((st.counselorTeacher || '').trim().toLowerCase())) {
      counselingStudentIds.add(st.id);
      if (st.className.trim()) counselingClassSet.add(st.className.trim());
    }
  });
  if (matchedTeacher) {
    getAllTeacherClasses(matchedTeacher).forEach((c) => {
      if (c.trim()) {
        counselingClassSet.add(c.trim());
        getStudentsForClass(students, c.trim(), settings.specialClassMemberships).forEach(
          (st) => counselingStudentIds.add(st.id)
        );
      }
    });
  }
  const counselingClasses = Array.from(counselingClassSet).sort(compareClassNames);

  // Determine effective allowedClasses & allowedSubjects per role
  let allowedClasses: string[] | null = null;
  let allowedSubjects: string[] | null = null;
  let emptyScopeNotice: string | null = null;
  let scopeSummary = 'Seluruh kelas & mata pelajaran sekolah';

  if (caps.isAdmin) {
    scopeSummary = 'Akses penuh administrator sekolah';
  } else if (caps.isPrincipal) {
    scopeSummary = 'Supervisi seluruh kelas, guru, presensi & nilai (Baca-Saja)';
  } else if (caps.isGuruMapel) {
    allowedSubjects = assignedSubjects;
    allowedClasses = assignedClasses.length > 0 ? assignedClasses : assignedSubjects.length > 0 ? null : [];
    if (assignedSubjects.length === 0) {
      emptyScopeNotice =
        'Penugasan mata pelajaran & kelas Anda belum diatur di Data Guru. Hubungi Admin untuk menautkan profil guru Anda.';
      scopeSummary = 'Belum ada penugasan mapel/kelas';
    } else if (assignedClasses.length > 0) {
      scopeSummary = `${assignedSubjects.join(', ')} · Kelas: ${assignedClasses.join(', ')}`;
    } else {
      scopeSummary = `${assignedSubjects.join(', ')} (Semua kelas hingga kelas diajar diatur di Data Guru)`;
    }
  } else if (caps.isWaliKelas) {
    allowedClasses = homeroomClasses;
    allowedSubjects = null; // Wali kelas monitors all subjects in their homeroom classes
    if (homeroomClasses.length === 0) {
      emptyScopeNotice =
        'Belum ada siswa atau kelas perwalian yang tertaut dengan nama Anda di Data Siswa (kolom Wali Kelas).';
      scopeSummary = 'Belum ada kelas perwalian tertaut';
    } else {
      const teachNote =
        assignedSubjects.length > 0 ? ` · Mengajar: ${assignedSubjects.join(', ')}` : '';
      scopeSummary = `Kelas Perwalian: ${homeroomClasses.join(', ')}${teachNote}`;
    }
  } else if (caps.isGuruBk) {
    allowedClasses = counselingClasses;
    allowedSubjects = null;
    if (counselingClasses.length === 0 && counselingStudentIds.size === 0) {
      emptyScopeNotice =
        'Belum ada siswa binaan BK atau kelas bimbingan yang tertaut pada nama Anda di Data Siswa / Data Guru.';
      scopeSummary = 'Belum ada siswa binaan tertaut';
    } else {
      scopeSummary = `Siswa Binaan BK: ${counselingStudentIds.size} siswa (${counselingClasses.join(', ')})`;
    }
  }

  const normSubj = (val: string) => val.trim().replace(/\s+/g, ' ').toLowerCase();

  const teachesClassAndSubject = (cls: string, subj: string): boolean => {
    const cleanSubj = normSubj(subj);
    const cleanCls = cls.trim();
    if (!cleanSubj) return false;
    if (matchedTeacher) {
      const tSubjects = getTeacherSubjects(matchedTeacher);
      const hasSubj = tSubjects.some((s) => normSubj(s) === cleanSubj);
      if (hasSubj) {
        const clsList = getTeacherClassesForSubject(matchedTeacher, subj);
        if (clsList.length === 0 || clsList.some((c) => areClassNamesEquivalent(c, cleanCls))) {
          return true;
        }
      }
    }
    return periodSchedules.some(
      (sc) =>
        normSubj(sc.subject) === cleanSubj &&
        areClassNamesEquivalent(sc.className, cleanCls)
    );
  };

  const canWriteGradeFor = (cls: string, subj: string): boolean => {
    if (caps.isAdmin) return true;
    if (caps.isPrincipal || caps.isGuruBk) return false;
    if (caps.isGuruMapel) {
      if (assignedSubjects.length === 0) return false;
      const inSubjects = assignedSubjects.some((s) => normSubj(s) === normSubj(subj));
      if (!inSubjects) return false;
      if (
        allowedClasses !== null &&
        !allowedClasses.some((c) => areClassNamesEquivalent(c, cls))
      ) {
        return false;
      }
      return teachesClassAndSubject(cls, subj) || assignedClasses.length === 0;
    }
    if (caps.isWaliKelas) {
      // Wali Kelas can monitor all subjects in homeroom, but only edit grades for subjects they teach (if any)
      if (!homeroomClasses.some((c) => areClassNamesEquivalent(c, cls))) return false;
      return teachesClassAndSubject(cls, subj);
    }
    return false;
  };

  const canWriteJournalFor = (cls: string, subj: string): boolean => {
    if (caps.isAdmin) return true;
    if (caps.isPrincipal) return false;
    if (caps.isGuruMapel) {
      if (assignedSubjects.length === 0) return false;
      if (!assignedSubjects.some((s) => normSubj(s) === normSubj(subj))) {
        return false;
      }
      if (
        allowedClasses !== null &&
        !allowedClasses.some((c) => areClassNamesEquivalent(c, cls))
      ) {
        return false;
      }
      return teachesClassAndSubject(cls, subj) || assignedClasses.length === 0;
    }
    if (caps.isWaliKelas) {
      return homeroomClasses.some((c) => areClassNamesEquivalent(c, cls));
    }
    if (caps.isGuruBk) {
      return counselingClasses.some((c) => areClassNamesEquivalent(c, cls));
    }
    return false;
  };

  const canEditStudentRecord = (st: Student): boolean => {
    if (caps.isAdmin) return true;
    if (caps.isPrincipal || caps.isGuruMapel) return false;
    if (caps.isWaliKelas) {
      return (
        homeroomClasses.some((c) => areClassNamesEquivalent(c, st.className)) ||
        userNamesLower.has((st.homeroomTeacher || '').trim().toLowerCase())
      );
    }
    if (caps.isGuruBk) {
      return (
        counselingStudentIds.has(st.id) ||
        counselingClasses.some((c) => areClassNamesEquivalent(c, st.className)) ||
        userNamesLower.has((st.counselorTeacher || '').trim().toLowerCase())
      );
    }
    return false;
  };

  const isOwnSchedule = (sch: TeachingSchedule): boolean => {
    if (caps.isAdmin || caps.isPrincipal) return true;
    if (caps.isGuruMapel) {
      if (assignedSubjects.length === 0) return false;
      const subjLower = normSubj(sch.subject);
      const clsClean = sch.className.trim();
      const schTeacherLower = (sch.teacherName || '').trim().toLowerCase();
      const nameMatches =
        !schTeacherLower ||
        userNamesLower.size === 0 ||
        userNamesLower.has(schTeacherLower);
      if (!nameMatches) return false;
      const inSubjects = assignedSubjects.some((s) => normSubj(s) === subjLower);
      if (!inSubjects) return false;
      if (
        allowedClasses !== null &&
        !allowedClasses.some((c) => areClassNamesEquivalent(c, clsClean))
      ) {
        return false;
      }
      return teachesClassAndSubject(clsClean, sch.subject) || assignedClasses.length === 0;
    }
    if (caps.isWaliKelas) {
      return homeroomClasses.some((c) => areClassNamesEquivalent(c, sch.className));
    }
    if (caps.isGuruBk) {
      return counselingClasses.some((c) => areClassNamesEquivalent(c, sch.className));
    }
    return false;
  };

  return {
    caps,
    matchedTeacher,
    matchedAccount,
    assignedSubjects,
    assignedClasses,
    homeroomClasses,
    counselingClasses,
    counselingStudentIds,
    allowedClasses,
    allowedSubjects,
    canWriteGradeFor,
    canWriteJournalFor,
    canEditStudentRecord,
    isOwnSchedule,
    scopeSummary,
    emptyScopeNotice,
  };
}

export function getPrintPrefsStorageKey(email?: string): string {
  const norm = normalizeEmailId(email || 'guest');
  return `portal_eguru_print_prefs_${norm || 'guest'}`;
}

export function loadUserPrintPreferences(
  email?: string
): Partial<ReportPrintPreferences> | null {
  try {
    const raw = window.localStorage.getItem(getPrintPrefsStorageKey(email));
    if (!raw) return null;
    const parsed = JSON.parse(raw) as Partial<ReportPrintPreferences>;
    return parsed && typeof parsed === 'object' ? parsed : null;
  } catch {
    return null;
  }
}

export function saveUserPrintPreferences(
  email: string | undefined,
  prefs: ReportPrintPreferences
): void {
  try {
    window.localStorage.setItem(getPrintPrefsStorageKey(email), JSON.stringify(prefs));
  } catch {
    // Ignore storage quota errors
  }
}
