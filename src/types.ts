export type MenuId =
  | 'dashboard'
  | 'journal'
  | 'schedule'
  | 'grades'
  | 'students'
  | 'teachers'
  | 'reports'
  | 'accounts'
  | 'settings';

export type ThemeId =
  | 'slate-indigo'
  | 'royal-blue'
  | 'emerald-forest'
  | 'crimson-charcoal'
  | 'midnight-dark';

export type AttendanceStatus = 'H' | 'S' | 'I' | 'A' | 'D';

export type GradeRowMarker = 'neutral' | 'green' | 'yellow' | 'red' | 'blue';

export type SemesterType = 'Ganjil' | 'Genap';

export type EffectiveDayMode = '5-hari' | '6-hari';

export type AcademicCalendarCategory =
  | 'libur_nasional'
  | 'libur_sekolah'
  | 'ujian'
  | 'rapat'
  | 'kegiatan';

export interface AcademicCalendarEvent {
  id: string;
  title: string;
  startDate: string; // YYYY-MM-DD
  endDate: string;   // YYYY-MM-DD
  category: AcademicCalendarCategory;
  isHoliday: boolean;
  academicYear: string;
  semester: SemesterType;
  description: string;
  updatedAt: string;
}

export type AuditLogAction =
  | 'create'
  | 'update'
  | 'delete'
  | 'import'
  | 'sync'
  | 'period_transfer'
  | 'restore'
  | 'reset';

export type AuditLogEntity =
  | 'journal'
  | 'schedule'
  | 'grade'
  | 'student'
  | 'teacher'
  | 'account'
  | 'settings'
  | 'calendar'
  | 'period'
  | 'database';

export interface AuditLogEntry {
  id: string;
  timestamp: string; // ISO string
  actorEmail: string;
  actorName: string;
  actorRole: AccountRole;
  action: AuditLogAction;
  entityType: AuditLogEntity;
  entityId: string;
  summary: string;
  academicYear: string;
  semester: SemesterType;
}

export interface StaffScopeRecord {
  email: string;
  teacherName: string;
  role: AccountRole;
  allowedSubjects: string[];
  allowedClasses: string[];
  allowedPairs?: string[];
  homeroomClasses: string[];
  counselingClasses: string[];
  updatedAt: string;
}

export type StudentStatus = 'Aktif' | 'Pindah' | 'Lulus' | 'Nonaktif';

export type TeacherEmploymentStatus = 'PNS' | 'PPPK' | 'Tetap Yayasan' | 'Honorer';

export type AccountRole =
  | 'Admin'
  | 'Guru Mapel'
  | 'Wali Kelas'
  | 'Guru BK'
  | 'Kepala Sekolah';

export type DayOfWeek =
  | 'Senin'
  | 'Selasa'
  | 'Rabu'
  | 'Kamis'
  | 'Jumat'
  | 'Sabtu';

export type PaperOrientation = 'portrait' | 'landscape';

export type PaperSizeId = 'A4' | 'F4' | 'Letter' | 'Legal' | 'A5';

export type PrintFontFamily =
  | 'Times New Roman'
  | 'Tahoma'
  | 'Arial'
  | 'Verdana'
  | 'Calibri'
  | 'Georgia';

export type ReportSectionId =
  | 'journal'
  | 'attendance'
  | 'attendance_monthly'
  | 'attendance_monitoring'
  | 'grades_daily'
  | 'grades'
  | 'grades_remedial'
  | 'grades_leger'
  | 'students_roster'
  | 'teacher_activity'
  | 'charts';
export type ReportType = ReportSectionId | 'package';

export type ReportChartId =
  | 'bar_class'
  | 'line_trend'
  | 'doughnut_attendance'
  | 'hbar_subject'
  | 'pie_kkm';

export type CoverElementId =
  | 'header'
  | 'title'
  | 'period'
  | 'teacher'
  | 'assignments'
  | 'footer'
  | 'wave'
  | 'lines';

export interface CoverBlockTransform {
  x: number;         // % from left of cover canvas (0-95)
  y: number;         // % from top of cover canvas (0-95)
  scale: number;     // size multiplier (0.45-2.4)
  widthPct?: number; // % width for text/header blocks (20-96)
}

export type CoverLayoutSettings = Record<CoverElementId, CoverBlockTransform>;

export interface TableLayoutPreference {
  widthPct?: number;      // 50 - 100 (% of printable area, default 100)
  fontSizePt?: number;    // 5.5 - 12 (pt)
  cellPaddingPx?: number; // 1.5 - 12 (px vertical padding)
  colWidthsPx?: number[]; // explicit column widths in px when column borders are dragged
}

export interface ReportPrintPreferences {
  reportType?: ReportType;
  selectedReportTypes: ReportSectionId[];
  selectedChartTypes?: ReportChartId[];
  selectedClasses: string[];
  selectedSubjects?: string[];
  selectedTeacherId?: string;
  subjectFilter: string;
  startDate: string;
  endDate: string;
  signerAccountId: string;
  showCover?: boolean;
  coverTitle?: string;
  coverTeacherLabel?: string;
  coverSemesterStyle?: 'GASAL' | 'GANJIL';
  coverExtraLines?: string;
  coverLayout?: Partial<CoverLayoutSettings>;
  showKop: boolean;
  showTtdKepsek: boolean;
  showTtdGuru: boolean;
  showSignatureImage: boolean;
  orientation: PaperOrientation;
  sheetOrientations?: Record<string, PaperOrientation>;
  tableLayouts?: Record<string, TableLayoutPreference>;
  paperSize: PaperSizeId;
  fontFamily: PrintFontFamily;
  signaturePosition?: SignaturePositionSettings;
}

export type SignatureLayoutPreset =
  | 'kiri-kanan'
  | 'kanan-kiri'
  | 'kiri'
  | 'tengah'
  | 'kanan'
  | 'bebas';

export interface SignaturePositionSettings {
  preset: SignatureLayoutPreset;
  principalX: number; // 0-88 (% from left)
  principalY: number; // 0-320 (px top offset)
  teacherX: number;   // 0-88 (% from left)
  teacherY: number;   // 0-320 (px top offset)
  showStamp: boolean;
  stampTarget: 'guru' | 'kepsek' | 'keduanya';
  principalSignatureSize: number;  // px height for Kepsek signature (16-320)
  principalSignatureWidth?: number; // px explicit width when stretched horizontally (20-480)
  teacherSignatureSize: number;    // px height for Guru signature (16-320)
  teacherSignatureWidth?: number;  // px explicit width when stretched horizontally (20-480)
  stampSize: number;               // px height/base size for school stamp (20-320)
  stampWidth?: number;             // px explicit width when stretched horizontally (20-360)
  principalBlockWidth?: number;    // px width of Kepsek block (150-420, default 220)
  teacherBlockWidth?: number;      // px width of Guru block (150-420, default 220)
  principalSigOffsetX: number;     // px free horizontal offset for Kepsek signature image
  principalSigOffsetY: number;     // px free vertical offset for Kepsek signature image
  teacherSigOffsetX: number;       // px free horizontal offset for Guru signature image
  teacherSigOffsetY: number;       // px free vertical offset for Guru signature image
  stampOffsetX: number;            // px free horizontal offset for school stamp image
  stampOffsetY: number;            // px free vertical offset for school stamp image
  signatureSize?: number;
}

export interface PortalIdentitySettings {
  webTitle: string;
  webSubtitle: string;
  sidebarTitle: string;
  sidebarSubtitle: string;
  sidebarLogo: string;
  loginTitle: string;
  loginSubtitle: string;
  loginFooterNote: string;
}

export interface Student {
  id: string;
  nis: string;
  nisn: string;
  name: string;
  className: string;
  absentNo: string;
  birthPlace: string;
  birthDate: string;
  email: string;
  photo: string;
  address: string;
  phone: string;
  gender: 'L' | 'P';
  status: StudentStatus;
  homeroomTeacher: string;
  counselorTeacher: string;
  entryYear: string;
  academicYear?: string;
  semester?: SemesterType;
}

export interface Teacher {
  id: string;
  nip: string;
  name: string;
  position: string;
  subject: string;
  subjects?: string[];
  subjectClasses?: Record<string, string[]>;
  email: string;
  phone: string;
  gender: 'L' | 'P';
  employmentStatus: TeacherEmploymentStatus;
  status: 'Aktif' | 'Cuti' | 'Nonaktif';
  address: string;
  photo: string;
  academicYear?: string;
  semester?: SemesterType;
}

export interface TeachingSchedule {
  id: string;
  day: DayOfWeek;
  jamKe: string;
  timeRange: string;
  className: string;
  subject: string;
  teacherName: string;
  room: string;
  academicYear: string;
  semester: SemesterType;
  notes: string;
}

export interface UserAccount {
  id: string;
  name: string;
  email: string;
  username?: string;
  hasPassword?: boolean;
  role: AccountRole;
  nip: string;
  status: 'Aktif' | 'Nonaktif';
  lastLogin: string;
  signatureImage: string;
  schoolStampImage: string;
}

export interface TeacherAccountSyncInput {
  enabled: boolean;
  previousAccountId?: string;
  email?: string;
  username: string;
  password?: string;
  role: AccountRole;
  status?: 'Aktif' | 'Nonaktif';
}

export interface AttendanceRecord {
  status: AttendanceStatus;
  note: string;
}

export type JournalStatus = 'Terlaksana' | 'Direncanakan';

export interface JournalEntry {
  id: string;
  date: string; // YYYY-MM-DD
  jamKe: string;
  className: string;
  subject: string;
  topic: string;
  activity: string;
  academicYear: string;
  semester: SemesterType;
  attendance: Record<string, AttendanceRecord>;
  status?: JournalStatus;
  createdAt: string;
}

export interface AttendanceImportSessionInput {
  existingJournalId?: string;
  date: string;
  jamKe: string;
  className: string;
  subject: string;
  topic: string;
  activity?: string;
  status?: JournalStatus;
  attendance: Record<string, AttendanceRecord>;
}

export interface AttendanceImportBatchResult {
  updatedCount: number;
  createdCount: number;
  totalStudentStatuses: number;
}

export interface MoveJournalsClassResult {
  movedCount: number;
  skippedConflict: number;
  deletedSourceCount: number;
  skippedForbidden: number;
}

export interface GradeEntry {
  id: string; // sanitized `${academicYear}__${semester}__${className}__${subject}__${examType}__${studentId}`
  className: string;
  subject: string;
  examType: string;
  studentId: string;
  score: number | null;
  note: string;
  marker: GradeRowMarker;
  academicYear: string;
  semester: SemesterType;
  updatedAt: string;
}

export interface GradeMatrixConfig {
  id: string; // deterministic `${academicYear}__${semester}__${className}__${subject}__${ownerEmail}`
  className: string;
  subject: string;
  ownerEmail: string;
  ownerName: string;
  examTypes: string[];
  academicYear: string;
  semester: SemesterType;
  updatedAt: string;
}

export type KopTextAlign = 'left' | 'center' | 'right' | 'justify';

export type KopLineKey = 'line1' | 'line2' | 'line3' | 'line4' | 'line5' | 'line6';

export interface KopLineStyle {
  fontSize: number; // pt (7-28)
  bold: boolean;
  italic: boolean;
  underline: boolean;
  align: KopTextAlign;
}

export interface KopSuratSettings {
  line1: string;
  line2: string;
  line3: string;
  line4: string;
  line5: string;
  line6: string;
  logoLeft: string;
  logoRight: string;
  logoLeftSize?: number;  // px width/height (28-150, default 72)
  logoRightSize?: number; // px width/height (28-150, default 72)
  fontFamily?: PrintFontFamily;
  lineSpacing?: number;   // CSS line-height multiplier (0.85-2.4, default 1.25)
  lineStyles?: Partial<Record<KopLineKey, KopLineStyle>>;
}

export interface PeriodMasterConfig {
  academicYear: string;
  semester: SemesterType;
  masterClasses: string[];
  masterSubjects: string[];
  masterExamTypes: string[];
  specialClassMemberships?: Record<string, string[]>;
}

export interface PeriodPullOptions {
  sourceAcademicYear: string;
  sourceSemester: SemesterType;
  targetAcademicYear: string;
  targetSemester: SemesterType;
  pullMasterData: boolean;
  pullStudents: boolean;
  studentMode: 'keep' | 'promote';
  excludeGraduatedOrInactive: boolean;
  pullTeachers: boolean;
  pullSchedules: boolean;
  conflictStrategy: 'merge' | 'replace';
  activateTargetPeriod?: boolean;
}

export interface PeriodPullResult {
  masterClassesCopied: number;
  masterSubjectsCopied: number;
  masterExamTypesCopied: number;
  specialClassesCopied: number;
  studentsCopied: number;
  studentsPromoted: number;
  studentsGraduated: number;
  studentsSkipped: number;
  teachersCopied: number;
  teachersSkipped: number;
  schedulesCopied: number;
  schedulesSkipped: number;
}

export interface LessonPeriodSlot {
  period: number;
  startTime: string;
  endTime: string;
  fridayStartTime?: string;
  fridayEndTime?: string;
}

export interface LessonBreakSlot {
  id: string;
  afterPeriod: number;
  label: string;
  timeRange: string;
  fridayTimeRange?: string;
}

export interface SystemSettings {
  academicYear: string;
  semester: SemesterType;
  effectiveDayMode?: EffectiveDayMode;
  baselineAcademicYear?: string;
  baselineSemester?: SemesterType;
  signatureLocation: string;
  principalTitle: string;
  principalName: string;
  principalNip: string;
  principalSignatureImage: string;
  defaultSchoolStampImage: string;
  teacherName: string;
  teacherNip: string;
  schoolName: string;
  email: string;
  themeId: ThemeId;
  identity: PortalIdentitySettings;
  signaturePosition: SignaturePositionSettings;
  reportPrintPreferences: ReportPrintPreferences;
  kopSurat: KopSuratSettings;
  masterClasses: string[];
  masterSubjects: string[];
  masterExamTypes: string[];
  masterAcademicYears: string[];
  specialClassMemberships?: Record<string, string[]>;
  periodConfigs?: Record<string, PeriodMasterConfig>;
  lessonPeriodSlots?: LessonPeriodSlot[];
  lessonBreakSlots?: LessonBreakSlot[];
}

export interface SessionState {
  isLoggedIn: boolean;
  authMethod?: 'google' | 'credentials';
  accountId?: string;
  username?: string;
  email: string;
  userName?: string;
  userRole?: AccountRole;
  academicYear: string;
  semester: SemesterType;
}

export interface PortalDatabase {
  students: Student[];
  teachers: Teacher[];
  schedules: TeachingSchedule[];
  accounts: UserAccount[];
  journals: JournalEntry[];
  grades: GradeEntry[];
  gradeMatrices?: GradeMatrixConfig[];
  academicEvents: AcademicCalendarEvent[];
  auditLogs: AuditLogEntry[];
  settings: SystemSettings;
  session: SessionState;
}
