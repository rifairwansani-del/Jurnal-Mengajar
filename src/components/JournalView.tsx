import React, { useEffect, useMemo, useRef, useState } from 'react';
import * as XLSX from 'xlsx';
import {
  ArrowRightLeft,
  BookOpen,
  CalendarClock,
  CheckCheck,
  CheckCircle2,
  ClipboardCheck,
  Copy,
  FileSpreadsheet,
  Grid3x3,
  Layers,
  Pencil,
  Plus,
  Save,
  Search,
  Trash2,
  Upload,
} from 'lucide-react';
import {
  AttendanceImportBatchResult,
  AttendanceImportSessionInput,
  AttendanceRecord,
  AttendanceStatus,
  JournalEntry,
  JournalStatus,
  MoveJournalsClassResult,
  PortalDatabase,
  SemesterType,
  Student,
} from '../types';
import {
  exportDatasetToPdf,
  exportDatasetToWordDoc,
  exportRowsToXls,
  exportRowsToXlsx,
  printDatasetExact,
} from '../utils/exportHelpers';
import {
  areClassNamesEquivalent,
  ATTENDANCE_STATUS_META,
  buildRepairedJournalEntry,
  compareClassNames,
  compareIsoDates,
  compareStudentsByClassAndAbsent,
  findTeachersForClassAndSubject,
  formatCompactDateId,
  formatShortDateId,
  getSpecialClassMemberIds,
  getStudentsForClass,
  getStudentsForPeriod,
  getTeacherSubjects,
  getTodayISO,
  isShiftedJournalEntry,
  isSpecialClass,
  isPlannedJournal,
  normalizeDateToISO,
  parseStrictDateToISO,
  resolveCanonicalClassName,
  resolveSubjectsForClassAndTeacher,
  summarizeJournalRow,
} from '../utils/portalHelpers';
import { resolveUserRoleScope } from '../utils/rolePermissions';
import {
  buildFormDraftKey,
  clearFormDraft,
  readFormDraft,
  writeFormDraft,
} from '../utils/formDraftStorage';
import { ConfirmDialogState } from './FeedbackUI';
import { FormModal } from './FormModal';
import { JamKeSelect } from './JamKeSelect';
import { StudentDetailModal } from './StudentDetailModal';
import { TableExportToolbar } from './TableExportToolbar';

interface JournalFormDraft {
  open: boolean;
  editingId: string | null;
  editingCreatedAt: string | null;
  editingPeriod: { academicYear: string; semester: SemesterType } | null;
  date: string;
  jamKe: string;
  className: string;
  subject: string;
  topic: string;
  activity: string;
  status: JournalStatus;
  checkingPlanned?: boolean;
  attendanceMap: Record<string, AttendanceRecord>;
}

interface JournalViewProps {
  db: PortalDatabase;
  draftJournal: { mode: 'edit' | 'duplicate'; entry: JournalEntry } | null;
  onClearDraft: () => void;
  onDirtyChange?: (dirty: boolean) => void;
  onUpsertJournal: (entry: JournalEntry) => void;
  onImportJournalsBatch: (incoming: Omit<JournalEntry, 'id' | 'createdAt'>[]) => number;
  onImportAttendanceBatch: (sessions: AttendanceImportSessionInput[]) => AttendanceImportBatchResult;
  onMoveJournalsClass: (params: {
    sourceClass: string;
    targetClass: string;
    journalIds?: string[];
    subject?: string;
    attendanceMapping: 'preserve_by_order' | 'reset_present';
    overwriteExisting?: boolean;
    deleteSource?: boolean;
  }) => MoveJournalsClassResult;
  onDeleteJournals: (ids: string[]) => void;
  onBatchUpdateJournals: (entries: JournalEntry[]) => void;
  onToast: (type: 'success' | 'error' | 'info', message: string) => void;
  onConfirm: (cfg: Omit<ConfirmDialogState, 'open'>) => void;
}

const STATUS_KEYS: AttendanceStatus[] = ['H', 'S', 'I', 'A', 'D'];

function normalizeAttText(value: unknown): string {
  return String(value ?? '')
    .trim()
    .toLowerCase()
    .replace(/\s+/g, ' ');
}

function sanitizeAttFilePart(value: string): string {
  return (value || 'Kelas')
    .replace(/[^a-zA-Z0-9_-]+/g, '_')
    .replace(/^_+|_+$/g, '')
    .slice(0, 40) || 'Kelas';
}

function parseAttendanceStatusCell(raw: unknown): AttendanceStatus | null | 'invalid' {
  const txt = normalizeAttText(raw);
  if (!txt || txt === '-') return null;
  if (
    txt === 'h' ||
    txt === 'hadir' ||
    txt === 'masuk' ||
    txt === 'v' ||
    txt === '✓' ||
    txt === '✔'
  ) {
    return 'H';
  }
  if (txt === 's' || txt === 'sakit') return 'S';
  if (txt === 'i' || txt === 'izin' || txt === 'ijin') return 'I';
  if (
    txt === 'a' ||
    txt === 'alpa' ||
    txt === 'alpha' ||
    txt === 'tanpa keterangan' ||
    txt === 'tk' ||
    txt === 'mangkir'
  ) {
    return 'A';
  }
  if (txt === 'd' || txt === 'dispen' || txt === 'dispensasi') return 'D';
  return 'invalid';
}

function resolveAcademicFallbackYearForMonth(academicYear: string, month: number): number {
  const m = academicYear.match(/(\d{4})\s*\/\s*(\d{4})/);
  if (m) {
    const startY = Number(m[1]);
    const endY = Number(m[2]);
    return month >= 7 ? startY : endY;
  }
  const single = academicYear.match(/(\d{4})/);
  if (single) return Number(single[1]);
  return new Date().getFullYear();
}

function parseAttendanceDateHeader(
  rawHeader: unknown,
  academicYear: string
): { date: string; jamKe?: string; subjectHint?: string; rawHeader: string } | null {
  const text = String(rawHeader ?? '').trim();
  if (!text) return null;
  const lower = normalizeAttText(text);
  if (
    [
      'no',
      'no.',
      'kelas',
      'nis',
      'nisn',
      'nama',
      'nama siswa',
      'status',
      'keterangan',
      'catatan',
      'h',
      's',
      'i',
      'a',
      'd',
      '%',
      '% hadir',
      'persen hadir',
      'jumlah',
      'total',
    ].includes(lower)
  ) {
    return null;
  }

  let jamKe: string | undefined;
  const jamMatch = text.match(/jam\s*(?:ke-?)?\s*([0-9]+(?:\s*[-–]\s*[0-9]+)?)/i);
  if (jamMatch) {
    jamKe = jamMatch[1].replace(/\s+/g, '');
  }

  let subjectHint: string | undefined;
  const parenMatch = text.match(/\(([^)]+)\)/);
  if (parenMatch) {
    const inside = parenMatch[1].trim();
    if (inside && !/^jam\s/i.test(inside) && !/^\d{1,4}[-/]\d{1,2}/.test(inside)) {
      subjectHint = inside;
    }
  }

  // Extract leading/contained YYYY-MM-DD or DD/MM/YYYY or DD-MM-YYYY
  const ymd = text.match(/(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})/);
  if (ymd) {
    const iso = normalizeDateToISO(`${ymd[1]}-${ymd[2]}-${ymd[3]}`, '');
    if (iso) return { date: iso, jamKe, subjectHint, rawHeader: text };
  }

  const dmy = text.match(/(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})/);
  if (dmy) {
    const iso = normalizeDateToISO(`${dmy[1]}/${dmy[2]}/${dmy[3]}`, '');
    if (iso) return { date: iso, jamKe, subjectHint, rawHeader: text };
  }

  // Compact DD/MM (e.g. "13/12" or "13/12 (Matematika)")
  const dm = text.match(/^(\d{1,2})[/-](\d{1,2})(?:\s|$|\(|·)/);
  if (dm) {
    const day = Number(dm[1]);
    const month = Number(dm[2]);
    if (day >= 1 && day <= 31 && month >= 1 && month <= 12) {
      const yr = resolveAcademicFallbackYearForMonth(academicYear, month);
      const iso = `${yr}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
      return { date: iso, jamKe, subjectHint, rawHeader: text };
    }
  }

  return null;
}

function splitAttendancePasteText(text: string): unknown[][] {
  return text
    .split(/\r?\n/)
    .map((l) => l.trim())
    .filter(Boolean)
    .map((line) => {
      if (line.includes('\t')) return line.split('\t');
      if (line.includes(';')) return line.split(';');
      return line.split(',');
    });
}

function downloadStyledAttendanceTemplateXlsx(params: {
  sheetName: string;
  headers: string[];
  rows: (string | number)[][];
  colWidths: number[];
  filename: string;
  guideRows: (string | number)[][];
}) {
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet([params.headers, ...params.rows]);
  ws['!cols'] = params.colWidths.map((wch) => ({ wch }));
  XLSX.utils.book_append_sheet(wb, ws, params.sheetName.slice(0, 31));

  if (params.guideRows.length > 0) {
    const guideWs = XLSX.utils.aoa_to_sheet(params.guideRows);
    guideWs['!cols'] = [{ wch: 26 }, { wch: 70 }];
    XLSX.utils.book_append_sheet(wb, guideWs, 'Panduan Impor');
  }

  XLSX.writeFile(
    wb,
    params.filename.endsWith('.xlsx') ? params.filename : `${params.filename}.xlsx`
  );
}

function findStudentByAttTokens(
  pool: Student[],
  nisToken: unknown,
  nisnToken: unknown,
  nameToken: unknown
): Student | undefined {
  const nis = String(nisToken ?? '').trim().toLowerCase();
  const nisn = String(nisnToken ?? '').trim().toLowerCase();
  const name = normalizeAttText(nameToken);

  if (nis) {
    const byNis = pool.find((s) => s.nis.trim().toLowerCase() === nis);
    if (byNis) return byNis;
  }
  if (nisn) {
    const byNisn = pool.find((s) => (s.nisn || '').trim().toLowerCase() === nisn);
    if (byNisn) return byNisn;
  }
  if (name) {
    const byName = pool.find((s) => normalizeAttText(s.name) === name);
    if (byName) return byName;
  }
  return undefined;
}

function resolveAttClassFromToken(
  token: unknown,
  candidateClasses: string[]
): string | undefined {
  const clean = normalizeAttText(token)
    .replace(/^kelas\s+/, '')
    .trim();
  if (!clean || clean === '-') return undefined;
  return candidateClasses.find((c) => areClassNamesEquivalent(c, clean));
}

function parseSingleMeetingAttendanceRows(
  rows: unknown[][],
  studentsPool: Student[]
): {
  items: { student: Student; status: AttendanceStatus; note: string }[];
  skippedInvalid: number;
} {
  let headerRowIdx = -1;
  let nisCol = -1;
  let nisnCol = -1;
  let nameCol = -1;
  let statusCol = -1;
  let noteCol = -1;

  for (let r = 0; r < Math.min(8, rows.length); r += 1) {
    const row = rows[r] || [];
    const tokens = row.map((c) => normalizeAttText(c));
    const foundNis = tokens.findIndex((t) => t === 'nis' || t === 'no induk');
    const foundNisn = tokens.findIndex((t) => t === 'nisn');
    const foundName = tokens.findIndex((t) => t === 'nama' || t === 'nama siswa');
    const foundStatus = tokens.findIndex(
      (t) =>
        t === 'status' ||
        t.startsWith('status ') ||
        t === 'kehadiran' ||
        t === 'presensi' ||
        t === 'absen'
    );
    const foundNote = tokens.findIndex(
      (t) => t === 'keterangan' || t === 'catatan' || t === 'note'
    );

    if (foundNis >= 0 || foundNisn >= 0 || foundName >= 0) {
      headerRowIdx = r;
      nisCol = foundNis;
      nisnCol = foundNisn;
      nameCol = foundName;
      statusCol = foundStatus;
      noteCol = foundNote;
      break;
    }
  }

  const items: { student: Student; status: AttendanceStatus; note: string }[] = [];
  let skippedInvalid = 0;
  const startRow = headerRowIdx >= 0 ? headerRowIdx + 1 : 0;

  for (let r = startRow; r < rows.length; r += 1) {
    const cols = rows[r] || [];
    if (cols.every((c) => String(c ?? '').trim() === '')) continue;

    let student: Student | undefined;
    let rawStatus: unknown;
    let rawNote: unknown;

    if (headerRowIdx >= 0) {
      student = findStudentByAttTokens(
        studentsPool,
        nisCol >= 0 ? cols[nisCol] : '',
        nisnCol >= 0 ? cols[nisnCol] : '',
        nameCol >= 0 ? cols[nameCol] : ''
      );
      if (!student) continue;
      if (statusCol >= 0) {
        rawStatus = cols[statusCol];
      } else {
        const lastIdentity = Math.max(nisCol, nisnCol, nameCol);
        rawStatus = cols[lastIdentity + 1];
      }
      if (noteCol >= 0) {
        rawNote = cols[noteCol];
      } else if (statusCol >= 0) {
        rawNote = cols[statusCol + 1];
      }
    } else {
      let idCol = -1;
      for (let c = 0; c < Math.min(4, cols.length); c += 1) {
        const found = findStudentByAttTokens(studentsPool, cols[c], cols[c], cols[c]);
        if (found) {
          idCol = c;
          student = found;
          break;
        }
      }
      if (!student || idCol < 0) continue;
      let valIdx = idCol + 1;
      while (valIdx < cols.length) {
        const tok = String(cols[valIdx] ?? '').trim();
        const tokLower = tok.toLowerCase();
        const isEcho =
          normalizeAttText(tok) === normalizeAttText(student.name) ||
          tokLower === student.nis.toLowerCase() ||
          (student.nisn && tokLower === student.nisn.toLowerCase());
        if (isEcho) valIdx += 1;
        else break;
      }
      rawStatus = cols[valIdx];
      rawNote = cols[valIdx + 1];
    }

    const parsed = parseAttendanceStatusCell(rawStatus);
    if (parsed === 'invalid') {
      skippedInvalid += 1;
      continue;
    }
    if (!parsed) continue;
    items.push({
      student,
      status: parsed,
      note: String(rawNote ?? '').trim().slice(0, 300),
    });
  }

  return { items, skippedInvalid };
}

function parseLedgerAttendanceRows(
  rows: unknown[][],
  studentsPool: Student[],
  academicYear: string
): {
  columns: { colIdx: number; date: string; jamKe?: string; subjectHint?: string; rawHeader: string }[];
  entriesByCol: Map<number, Record<string, AttendanceRecord>>;
  totalStatuses: number;
  skippedInvalid: number;
  noMatchingCols: boolean;
} {
  let headerRowIdx = -1;
  let nisCol = -1;
  let nisnCol = -1;
  let nameCol = -1;
  let columns: { colIdx: number; date: string; jamKe?: string; subjectHint?: string; rawHeader: string }[] = [];

  for (let r = 0; r < Math.min(8, rows.length); r += 1) {
    const row = rows[r] || [];
    const tokens = row.map((c) => normalizeAttText(c));
    const fNis = tokens.findIndex((t) => t === 'nis' || t === 'no induk');
    const fNisn = tokens.findIndex((t) => t === 'nisn');
    const fName = tokens.findIndex((t) => t === 'nama' || t === 'nama siswa');
    const detectedCols: { colIdx: number; date: string; jamKe?: string; subjectHint?: string; rawHeader: string }[] = [];
    row.forEach((cell, cIdx) => {
      const parsed = parseAttendanceDateHeader(cell, academicYear);
      if (parsed) {
        detectedCols.push({ colIdx: cIdx, ...parsed });
      }
    });
    if ((fNis >= 0 || fNisn >= 0 || fName >= 0) && detectedCols.length > 0) {
      headerRowIdx = r;
      nisCol = fNis;
      nisnCol = fNisn;
      nameCol = fName;
      columns = detectedCols;
      break;
    }
  }

  if (headerRowIdx < 0 || columns.length === 0) {
    return {
      columns: [],
      entriesByCol: new Map(),
      totalStatuses: 0,
      skippedInvalid: 0,
      noMatchingCols: true,
    };
  }

  const entriesByCol = new Map<number, Record<string, AttendanceRecord>>();
  columns.forEach((c) => entriesByCol.set(c.colIdx, {}));
  let totalStatuses = 0;
  let skippedInvalid = 0;

  for (let r = headerRowIdx + 1; r < rows.length; r += 1) {
    const cols = rows[r] || [];
    if (cols.every((c) => String(c ?? '').trim() === '')) continue;
    const student = findStudentByAttTokens(
      studentsPool,
      nisCol >= 0 ? cols[nisCol] : '',
      nisnCol >= 0 ? cols[nisnCol] : '',
      nameCol >= 0 ? cols[nameCol] : ''
    );
    if (!student) continue;

    columns.forEach((col) => {
      const parsed = parseAttendanceStatusCell(cols[col.colIdx]);
      if (parsed === 'invalid') {
        skippedInvalid += 1;
        return;
      }
      if (!parsed) return;
      entriesByCol.get(col.colIdx)![student.id] = { status: parsed, note: '' };
      totalStatuses += 1;
    });
  }

  return {
    columns,
    entriesByCol,
    totalStatuses,
    skippedInvalid,
    noMatchingCols: false,
  };
}

export function JournalView({
  db,
  draftJournal,
  onClearDraft,
  onDirtyChange,
  onUpsertJournal,
  onImportJournalsBatch,
  onImportAttendanceBatch,
  onMoveJournalsClass,
  onDeleteJournals,
  onBatchUpdateJournals,
  onToast,
  onConfirm,
}: JournalViewProps) {
  const { students, teachers, journals, schedules, settings, session } = db;
  const roleScope = useMemo(() => resolveUserRoleScope(db), [db]);
  const { caps } = roleScope;

  // Section 1: Form state
  const [editingId, setEditingId] = useState<string | null>(null);
  const [editingCreatedAt, setEditingCreatedAt] = useState<string | null>(null);
  const [editingPeriod, setEditingPeriod] = useState<{
    academicYear: string;
    semester: SemesterType;
  } | null>(null);
  const [date, setDate] = useState<string>(getTodayISO());
  const [jamKe, setJamKe] = useState<string>('1-2');
  const [className, setClassName] = useState<string>('');
  const [subject, setSubject] = useState<string>('');
  const [topic, setTopic] = useState<string>('');
  const [activity, setActivity] = useState<string>('');
  const [formStatus, setFormStatus] = useState<JournalStatus>('Terlaksana');
  const [checkingPlanned, setCheckingPlanned] = useState<boolean>(false);
  const [attendanceMap, setAttendanceMap] = useState<Record<string, AttendanceRecord>>({});

  // Section 2: History & Planned filter, bulk selection & import
  const [historyClassFilter, setHistoryClassFilter] = useState<string>('');
  const [historySearch, setHistorySearch] = useState<string>('');
  const [plannedClassFilter, setPlannedClassFilter] = useState<string>('');
  const [plannedSearch, setPlannedSearch] = useState<string>('');
  const [selectedIds, setSelectedIds] = useState<Set<string>>(new Set());
  const [selectedPlannedIds, setSelectedPlannedIds] = useState<Set<string>>(new Set());
  const [showImportBox, setShowImportBox] = useState(false);
  const [importDefaultStatus, setImportDefaultStatus] = useState<JournalStatus>('Direncanakan');
  const [pasteText, setPasteText] = useState('');
  const fileInputRef = useRef<HTMLInputElement | null>(null);

  // Section 3: Horizontal Attendance Ledger
  const [ledgerClass, setLedgerClass] = useState<string>('');
  const [ledgerSubject, setLedgerSubject] = useState<string>('');
  const [ledgerEdits, setLedgerEdits] = useState<Record<string, Record<string, AttendanceStatus>>>({});
  const [ledgerDirty, setLedgerDirty] = useState(false);
  const [formModalOpen, setFormModalOpen] = useState(false);
  const [detailStudent, setDetailStudent] = useState<Student | null>(null);
  const [activeSubMenu, setActiveSubMenu] = useState<'history' | 'planned' | 'ledger'>('history');

  // Section 4: Attendance Import (Single Class)
  const [singleAttImportOpen, setSingleAttImportOpen] = useState(false);
  const [singleAttClass, setSingleAttClass] = useState('');
  const [singleAttSubject, setSingleAttSubject] = useState('');
  const [singleAttMode, setSingleAttMode] = useState<'single' | 'ledger'>('single');
  const [singleAttDate, setSingleAttDate] = useState<string>(getTodayISO());
  const [singleAttJamKe, setSingleAttJamKe] = useState<string>('1-2');
  const [singleAttTopic, setSingleAttTopic] = useState<string>('');
  const [singleAttPasteText, setSingleAttPasteText] = useState<string>('');
  const singleAttFileInputRef = useRef<HTMLInputElement | null>(null);

  // Section 5: Attendance Import (Multi-Class)
  const [multiAttImportOpen, setMultiAttImportOpen] = useState(false);
  const [multiAttSubject, setMultiAttSubject] = useState('');
  const [multiAttMode, setMultiAttMode] = useState<'single' | 'ledger'>('single');
  const [multiAttDate, setMultiAttDate] = useState<string>(getTodayISO());
  const [multiAttJamKe, setMultiAttJamKe] = useState<string>('1-2');
  const [multiAttTopic, setMultiAttTopic] = useState<string>('');
  const [multiAttSelectedClasses, setMultiAttSelectedClasses] = useState<string[]>([]);
  const [multiAttPasteText, setMultiAttPasteText] = useState<string>('');
  const multiAttFileInputRef = useRef<HTMLInputElement | null>(null);

  // Section 6: Move / Copy Attendance Between Classes
  const [moveClassOpen, setMoveClassOpen] = useState(false);
  const [moveSourceClass, setMoveSourceClass] = useState('');
  const [moveTargetClass, setMoveTargetClass] = useState('');
  const [moveSubjectFilter, setMoveSubjectFilter] = useState('ALL');
  const [moveScopeMode, setMoveScopeMode] = useState<'all' | 'selected'>('all');
  const [moveSelectedJournalIds, setMoveSelectedJournalIds] = useState<string[]>([]);
  const [moveAttendanceMapping, setMoveAttendanceMapping] = useState<'preserve_by_order' | 'reset_present'>('preserve_by_order');
  const [moveOverwriteExisting, setMoveOverwriteExisting] = useState(false);
  const [moveDeleteSource, setMoveDeleteSource] = useState(true);

  const draftStorageKey = useMemo(
    () =>
      buildFormDraftKey(
        'journal',
        session.email || session.accountId || session.userName,
        session.academicYear,
        session.semester
      ),
    [session.email, session.accountId, session.userName, session.academicYear, session.semester]
  );
  const restoredDraftRef = useRef(false);

  useEffect(() => {
    if (restoredDraftRef.current) return;
    restoredDraftRef.current = true;
    if (!caps.canWriteJournals || draftJournal) return;
    const saved = readFormDraft<JournalFormDraft>(draftStorageKey);
    if (!saved || !saved.open) return;
    setEditingId(typeof saved.editingId === 'string' ? saved.editingId : null);
    setEditingCreatedAt(typeof saved.editingCreatedAt === 'string' ? saved.editingCreatedAt : null);
    setEditingPeriod(
      saved.editingPeriod &&
        typeof saved.editingPeriod.academicYear === 'string' &&
        (saved.editingPeriod.semester === 'Ganjil' || saved.editingPeriod.semester === 'Genap')
        ? saved.editingPeriod
        : null
    );
    if (typeof saved.date === 'string') setDate(saved.date);
    if (typeof saved.jamKe === 'string') setJamKe(saved.jamKe);
    if (typeof saved.className === 'string') setClassName(saved.className);
    if (typeof saved.subject === 'string') setSubject(saved.subject);
    if (typeof saved.topic === 'string') setTopic(saved.topic);
    if (typeof saved.activity === 'string') setActivity(saved.activity);
    setFormStatus(saved.status === 'Direncanakan' ? 'Direncanakan' : 'Terlaksana');
    setCheckingPlanned(Boolean(saved.checkingPlanned));
    if (saved.attendanceMap && typeof saved.attendanceMap === 'object' && !Array.isArray(saved.attendanceMap)) {
      setAttendanceMap(saved.attendanceMap);
    }
    setFormModalOpen(true);
  }, [draftStorageKey, caps.canWriteJournals, draftJournal]);

  useEffect(() => {
    if (!formModalOpen) return;
    writeFormDraft<JournalFormDraft>(draftStorageKey, {
      open: true,
      editingId,
      editingCreatedAt,
      editingPeriod,
      date,
      jamKe,
      className,
      subject,
      topic,
      activity,
      status: formStatus,
      checkingPlanned,
      attendanceMap,
    });
  }, [
    formModalOpen,
    draftStorageKey,
    editingId,
    editingCreatedAt,
    editingPeriod,
    date,
    jamKe,
    className,
    subject,
    topic,
    activity,
    formStatus,
    checkingPlanned,
    attendanceMap,
  ]);

  useEffect(() => {
    const hasUnsaved = activeSubMenu === 'ledger' && ledgerDirty;
    onDirtyChange?.(hasUnsaved);
    return () => {
      onDirtyChange?.(false);
    };
  }, [activeSubMenu, ledgerDirty, onDirtyChange]);

  const assignedFormTeachers = useMemo(
    () => (className ? findTeachersForClassAndSubject(teachers, className, subject) : []),
    [teachers, className, subject]
  );

  const assignedLedgerTeachers = useMemo(
    () =>
      ledgerClass
        ? findTeachersForClassAndSubject(
            teachers,
            ledgerClass,
            ledgerSubject === 'ALL' ? '' : ledgerSubject
          )
        : [],
    [teachers, ledgerClass, ledgerSubject]
  );

  const classOptions = useMemo(() => {
    if (roleScope.allowedClasses !== null) {
      return roleScope.allowedClasses;
    }
    const list: string[] = [];
    const addUniqueClass = (raw: string) => {
      const clean = (raw || '').trim();
      if (!clean) return;
      if (!list.some((existing) => areClassNamesEquivalent(existing, clean))) {
        list.push(clean);
      }
    };
    settings.masterClasses.forEach(addUniqueClass);
    Object.keys(settings.specialClassMemberships || {}).forEach(addUniqueClass);
    students.forEach((s) => addUniqueClass(s.className));
    journals.forEach((j) => {
      if (
        (j.academicYear || '').trim() === (session.academicYear || '').trim() &&
        j.semester === session.semester &&
        !isShiftedJournalEntry(j)
      ) {
        addUniqueClass(j.className);
      }
    });
    return list.sort(compareClassNames);
  }, [
    roleScope.allowedClasses,
    settings.masterClasses,
    settings.specialClassMemberships,
    students,
    journals,
    session.academicYear,
    session.semester,
  ]);

  const subjectOptions = useMemo(() => {
    if (caps.isGuruMapel && roleScope.allowedSubjects !== null) {
      return roleScope.allowedSubjects;
    }
    const set = new Set(settings.masterSubjects);
    if (caps.isGuruBk) set.add('Bimbingan Konseling');
    teachers.forEach((t) => {
      getTeacherSubjects(t).forEach((subj) => set.add(subj));
    });
    return Array.from(set);
  }, [caps.isGuruMapel, caps.isGuruBk, roleScope.allowedSubjects, settings.masterSubjects, teachers]);

  // Reset bulk selection when active academic period changes
  useEffect(() => {
    setSelectedIds(new Set());
    setSelectedPlannedIds(new Set());
  }, [session.academicYear, session.semester]);

  // Apply external draft (from Dashboard Edit/Duplicate or Schedule)
  useEffect(() => {
    if (!draftJournal) return;
    const { mode, entry } = draftJournal;
    const plannedEdit = mode === 'edit' && isPlannedJournal(entry);
    setEditingId(mode === 'edit' ? entry.id : null);
    setEditingCreatedAt(mode === 'edit' ? entry.createdAt : null);
    setEditingPeriod(
      mode === 'edit'
        ? { academicYear: entry.academicYear, semester: entry.semester }
        : null
    );
    setDate(mode === 'edit' ? normalizeDateToISO(entry.date, getTodayISO()) : getTodayISO());
    setJamKe(entry.jamKe);
    setClassName(entry.className);
    setSubject(entry.subject);
    setTopic(
      mode === 'edit'
        ? entry.topic
        : entry.topic
        ? `${entry.topic} (Salinan)`
        : ''
    );
    setActivity(entry.activity);
    setFormStatus(plannedEdit ? 'Terlaksana' : mode === 'edit' && isPlannedJournal(entry) ? 'Direncanakan' : 'Terlaksana');
    setCheckingPlanned(plannedEdit);
    setAttendanceMap(JSON.parse(JSON.stringify(entry.attendance)));
    setFormModalOpen(true);
    onClearDraft();
  }, [draftJournal, onClearDraft]);

  const studentsInSelectedClass = useMemo(
    () =>
      getStudentsForClass(students, className, settings.specialClassMemberships).sort(
        compareStudentsByClassAndAbsent
      ),
    [students, className, settings.specialClassMemberships]
  );

  // Sync attendanceMap keys whenever className changes in new mode
  useEffect(() => {
    if (!className) {
      setAttendanceMap({});
      return;
    }
    setAttendanceMap((prev) => {
      const next: Record<string, AttendanceRecord> = {};
      studentsInSelectedClass.forEach((s) => {
        next[s.id] = prev[s.id] ?? { status: 'H', note: '' };
      });
      return next;
    });
  }, [className, studentsInSelectedClass]);

  const handleSetAllPresent = () => {
    const next: Record<string, AttendanceRecord> = {};
    studentsInSelectedClass.forEach((s) => {
      next[s.id] = { status: 'H', note: attendanceMap[s.id]?.note || '' };
    });
    setAttendanceMap(next);
    onToast('info', `Seluruh siswa kelas ${className} diatur Hadir (H).`);
  };

  const resolveSubjectForClass = (
    cls: string,
    currentSubject: string
  ): { nextSubject: string; matchedSubjects: string[] } => {
    if (!cls) {
      return {
        nextSubject: caps.isGuruBk
          ? subjectOptions.find((s) => s.toLowerCase().includes('konseling')) || 'Bimbingan Konseling'
          : subjectOptions.length === 1
          ? subjectOptions[0]
          : currentSubject,
        matchedSubjects: [],
      };
    }

    const { matchedSubjects, autoSubject } = resolveSubjectsForClassAndTeacher({
      className: cls,
      teachers,
      activeTeacher: roleScope.matchedTeacher,
      schedules,
      academicYear: session.academicYear,
      semester: session.semester,
      teacherNames: session.userName ? [session.userName] : [],
      availableSubjects: subjectOptions,
      isGuruBk: caps.isGuruBk,
    });

    if (autoSubject) {
      return { nextSubject: autoSubject, matchedSubjects };
    }
    if (matchedSubjects.length > 1) {
      const keepExistingForPureAdmin =
        !roleScope.matchedTeacher &&
        caps.isAdmin &&
        currentSubject &&
        matchedSubjects.some((s) => s.toLowerCase() === currentSubject.toLowerCase());
      return {
        nextSubject: keepExistingForPureAdmin ? currentSubject : '',
        matchedSubjects,
      };
    }
    if (caps.isGuruBk) {
      return {
        nextSubject:
          subjectOptions.find((s) => s.toLowerCase().includes('konseling')) ||
          'Bimbingan Konseling',
        matchedSubjects,
      };
    }
    return {
      nextSubject: subjectOptions.length === 1 ? subjectOptions[0] : currentSubject,
      matchedSubjects,
    };
  };

  const formMatchedSubjects = useMemo(
    () =>
      className
        ? resolveSubjectsForClassAndTeacher({
            className,
            teachers,
            activeTeacher: roleScope.matchedTeacher,
            schedules,
            academicYear: session.academicYear,
            semester: session.semester,
            teacherNames: session.userName ? [session.userName] : [],
            availableSubjects: subjectOptions,
            isGuruBk: caps.isGuruBk,
          }).matchedSubjects
        : [],
    [
      className,
      teachers,
      roleScope.matchedTeacher,
      schedules,
      session.academicYear,
      session.semester,
      session.userName,
      subjectOptions,
      caps.isGuruBk,
    ]
  );

  const resetForm = (initialStatus: JournalStatus = 'Terlaksana') => {
    setEditingId(null);
    setEditingCreatedAt(null);
    setEditingPeriod(null);
    setDate(getTodayISO());
    setJamKe('1-2');
    const initialClass = classOptions.length === 1 ? classOptions[0] : '';
    setClassName(initialClass);
    setSubject(resolveSubjectForClass(initialClass, '').nextSubject);
    setTopic('');
    setActivity('');
    setFormStatus(initialStatus);
    setCheckingPlanned(false);
    setAttendanceMap({});
  };

  const submitJournalWithStatus = (targetStatus: JournalStatus) => {
    if (!caps.canWriteJournals) {
      onToast('error', 'Peran Anda hanya memiliki akses baca.');
      return;
    }
    if (!date) {
      onToast('error', 'Tanggal pertemuan wajib diisi.');
      return;
    }
    if (!className) {
      onToast('error', 'Silakan pilih Kelas terlebih dahulu.');
      return;
    }
    if (!subject) {
      onToast('error', 'Silakan pilih Mata Pelajaran terlebih dahulu.');
      return;
    }
    if (!topic.trim()) {
      onToast('error', 'Materi Pokok wajib diisi.');
      return;
    }

    const existingEntry = editingId ? journals.find((j) => j.id === editingId) : undefined;
    if (!roleScope.canWriteJournalFor(className, subject)) {
      onToast(
        'error',
        `Anda tidak memiliki izin menulis jurnal untuk ${subject} di kelas ${className}.`
      );
      return;
    }
    if (
      existingEntry &&
      !roleScope.canWriteJournalFor(existingEntry.className, existingEntry.subject)
    ) {
      onToast('error', 'Anda tidak memiliki izin mengubah jurnal di luar lingkup Anda.');
      return;
    }

    const normalizedDate = normalizeDateToISO(date, getTodayISO());
    const canonicalClass = resolveCanonicalClassName(className, classOptions) || className.trim();
    const entry: JournalEntry = {
      id: editingId ?? `jrn-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
      date: normalizedDate,
      jamKe: jamKe.trim() || '-',
      className: canonicalClass,
      subject,
      topic: topic.trim(),
      activity: activity.trim() || '-',
      academicYear:
        (editingId && (editingPeriod?.academicYear || existingEntry?.academicYear)) ||
        session.academicYear,
      semester:
        (editingId && (editingPeriod?.semester || existingEntry?.semester)) ||
        session.semester,
      attendance: attendanceMap,
      status: targetStatus,
      createdAt:
        (editingId && (editingCreatedAt || existingEntry?.createdAt)) ||
        new Date().toISOString(),
    };

    onUpsertJournal(entry);
    if (targetStatus === 'Direncanakan') {
      onToast(
        'success',
        editingId
          ? `Rencana jurnal kelas ${className} (${formatShortDateId(normalizedDate)}) diperbarui.`
          : `Rencana jurnal kelas ${className} (${formatShortDateId(normalizedDate)}) berhasil disimpan.`
      );
    } else if (checkingPlanned || (existingEntry && isPlannedJournal(existingEntry))) {
      onToast(
        'success',
        `Jurnal kelas ${className} (${formatShortDateId(normalizedDate)}) telah dicek & ditandai Terlaksana.`
      );
    } else {
      onToast(
        'success',
        editingId
          ? `Jurnal kelas ${className} (${formatShortDateId(normalizedDate)}) berhasil diperbarui.`
          : `Jurnal & presensi kelas ${className} berhasil disimpan.`
      );
    }
    clearFormDraft(draftStorageKey);
    resetForm();
    setFormModalOpen(false);
  };

  const handleSaveJournal = (e: React.FormEvent) => {
    e.preventDefault();
    submitJournalWithStatus(formStatus);
  };

  const handleStartEdit = (entry: JournalEntry, options?: { checkAndComplete?: boolean }) => {
    if (!caps.canWriteJournals || !roleScope.canWriteJournalFor(entry.className, entry.subject)) {
      onToast('error', 'Jurnal ini berstatus baca-saja sesuai lingkup peran Anda.');
      return;
    }
    const isCheckFlow = Boolean(options?.checkAndComplete && isPlannedJournal(entry));
    setEditingId(entry.id);
    setEditingCreatedAt(entry.createdAt);
    setEditingPeriod({ academicYear: entry.academicYear, semester: entry.semester });
    setDate(normalizeDateToISO(entry.date, getTodayISO()));
    setJamKe(entry.jamKe);
    setClassName(entry.className);
    setSubject(entry.subject);
    setTopic(entry.topic);
    setActivity(entry.activity);
    setFormStatus(isCheckFlow ? 'Terlaksana' : isPlannedJournal(entry) ? 'Direncanakan' : 'Terlaksana');
    setCheckingPlanned(isCheckFlow);
    setAttendanceMap(JSON.parse(JSON.stringify(entry.attendance)));
    setFormModalOpen(true);
  };

  const handleStartDuplicate = (entry: JournalEntry, targetStatus: JournalStatus = 'Terlaksana') => {
    if (!caps.canWriteJournals || !roleScope.canWriteJournalFor(entry.className, entry.subject)) {
      onToast('error', 'Anda tidak memiliki izin menduplikat jurnal di luar lingkup peran Anda.');
      return;
    }
    setEditingId(null);
    setEditingCreatedAt(null);
    setEditingPeriod(null);
    setDate(getTodayISO());
    setJamKe(entry.jamKe);
    setClassName(entry.className);
    setSubject(entry.subject);
    setTopic(`${entry.topic} (Salinan)`);
    setActivity(entry.activity);
    setFormStatus(targetStatus);
    setCheckingPlanned(false);
    setAttendanceMap(JSON.parse(JSON.stringify(entry.attendance)));
    setFormModalOpen(true);
    onToast('info', 'Draft jurnal disalin. Sesuaikan tanggal/materi lalu klik Simpan.');
  };

  const buildCompletedJournalPayload = (entry: JournalEntry): JournalEntry => {
    const classStudents = getStudentsForClass(
      students,
      entry.className,
      settings.specialClassMemberships
    );
    const nextAtt: Record<string, AttendanceRecord> = { ...(entry.attendance || {}) };
    classStudents.forEach((s) => {
      if (!nextAtt[s.id]) {
        nextAtt[s.id] = { status: 'H', note: '' };
      }
    });
    return {
      ...entry,
      attendance: nextAtt,
      status: 'Terlaksana',
    };
  };

  const handleQuickMarkCompleted = (entry: JournalEntry) => {
    if (!caps.canWriteJournals || !roleScope.canWriteJournalFor(entry.className, entry.subject)) {
      onToast('error', 'Anda tidak memiliki izin memperbarui jurnal ini.');
      return;
    }
    onUpsertJournal(buildCompletedJournalPayload(entry));
    setSelectedPlannedIds((prev) => {
      const next = new Set(prev);
      next.delete(entry.id);
      return next;
    });
    onToast(
      'success',
      `Rencana jurnal ${entry.className} (${formatShortDateId(entry.date)}) ditandai Terlaksana.`
    );
  };

  // Active period journals (sorted chronologically from earliest start date & scoped by role)
  const activeJournals = useMemo(
    () =>
      journals
        .filter((j) => {
          if (
            (j.academicYear || '').trim() !== (session.academicYear || '').trim() ||
            j.semester !== session.semester
          ) {
            return false;
          }
          if (caps.isAdmin || caps.isPrincipal) return true;
          if (caps.isGuruMapel) return roleScope.canWriteJournalFor(j.className, j.subject);
          if (caps.isWaliKelas) {
            return roleScope.homeroomClasses.some((c) =>
              areClassNamesEquivalent(c, j.className)
            );
          }
          if (caps.isGuruBk) {
            return roleScope.counselingClasses.some((c) =>
              areClassNamesEquivalent(c, j.className)
            );
          }
          return false;
        })
        .sort((a, b) => {
          const dateDiff = compareIsoDates(a.date, b.date);
          if (dateDiff !== 0) return dateDiff;
          const jamDiff = (a.jamKe || '').localeCompare(b.jamKe || '', 'id', { numeric: true });
          if (jamDiff !== 0) return jamDiff;
          return (a.createdAt || '').localeCompare(b.createdAt || '');
        }),
    [journals, session.academicYear, session.semester, caps, roleScope]
  );

  const completedJournals = useMemo(
    () => activeJournals.filter((j) => !isPlannedJournal(j)),
    [activeJournals]
  );

  const plannedJournals = useMemo(
    () => activeJournals.filter((j) => isPlannedJournal(j)),
    [activeJournals]
  );

  // Filtered History (Terlaksana)
  const filteredHistory = useMemo(() => {
    const q = historySearch.trim().toLowerCase();
    return completedJournals.filter((j) => {
      if (
        historyClassFilter &&
        historyClassFilter !== 'ALL' &&
        !areClassNamesEquivalent(j.className, historyClassFilter)
      ) {
        return false;
      }
      if (q) {
        const matchTopic = j.topic.toLowerCase().includes(q);
        const matchSubject = j.subject.toLowerCase().includes(q);
        const matchActivity = j.activity.toLowerCase().includes(q);
        if (!matchTopic && !matchSubject && !matchActivity) return false;
      }
      return true;
    });
  }, [completedJournals, historyClassFilter, historySearch]);

  // Filtered Planned (Direncanakan)
  const filteredPlanned = useMemo(() => {
    const q = plannedSearch.trim().toLowerCase();
    return plannedJournals.filter((j) => {
      if (
        plannedClassFilter &&
        plannedClassFilter !== 'ALL' &&
        !areClassNamesEquivalent(j.className, plannedClassFilter)
      ) {
        return false;
      }
      if (q) {
        const matchTopic = j.topic.toLowerCase().includes(q);
        const matchSubject = j.subject.toLowerCase().includes(q);
        const matchActivity = j.activity.toLowerCase().includes(q);
        if (!matchTopic && !matchSubject && !matchActivity) return false;
      }
      return true;
    });
  }, [plannedJournals, plannedClassFilter, plannedSearch]);

  const historyEmptyDiagnostic = useMemo(() => {
    const selectedCls =
      historyClassFilter && historyClassFilter !== 'ALL' ? historyClassFilter : '';
    const plannedForClass = selectedCls
      ? plannedJournals.filter((j) => areClassNamesEquivalent(j.className, selectedCls)).length
      : 0;
    const otherPeriodMatches = selectedCls
      ? journals.filter(
          (j) =>
            ((j.academicYear || '').trim() !== (session.academicYear || '').trim() ||
              j.semester !== session.semester) &&
            areClassNamesEquivalent(j.className, selectedCls) &&
            (caps.isAdmin ||
              caps.isPrincipal ||
              (caps.isGuruMapel && roleScope.canWriteJournalFor(j.className, j.subject)) ||
              (caps.isWaliKelas &&
                roleScope.homeroomClasses.some((c) => areClassNamesEquivalent(c, j.className))) ||
              (caps.isGuruBk &&
                roleScope.counselingClasses.some((c) => areClassNamesEquivalent(c, j.className))))
        )
      : [];
    const otherPeriodLabels = Array.from(
      new Set(
        otherPeriodMatches.map(
          (j) => `${j.academicYear || '-'} (${j.semester || 'Ganjil'})`
        )
      )
    );
    const availableCompletedClasses = Array.from(
      new Set(completedJournals.map((j) => j.className).filter(Boolean))
    ).sort(compareClassNames);
    return {
      selectedCls,
      plannedForClass,
      otherPeriodCount: otherPeriodMatches.length,
      otherPeriodLabels,
      availableCompletedClasses,
    };
  }, [
    historyClassFilter,
    plannedJournals,
    journals,
    completedJournals,
    session.academicYear,
    session.semester,
    caps,
    roleScope,
  ]);

  const plannedEmptyDiagnostic = useMemo(() => {
    const selectedCls =
      plannedClassFilter && plannedClassFilter !== 'ALL' ? plannedClassFilter : '';
    const completedForClass = selectedCls
      ? completedJournals.filter((j) => areClassNamesEquivalent(j.className, selectedCls)).length
      : 0;
    return { selectedCls, completedForClass };
  }, [plannedClassFilter, completedJournals]);

  const toggleSelectRow = (id: string) => {
    setSelectedIds((prev) => {
      const next = new Set(prev);
      if (next.has(id)) next.delete(id);
      else next.add(id);
      return next;
    });
  };

  const toggleSelectAll = () => {
    if (
      filteredHistory.length > 0 &&
      filteredHistory.every((j) => selectedIds.has(j.id))
    ) {
      setSelectedIds(new Set());
    } else {
      setSelectedIds(new Set(filteredHistory.map((j) => j.id)));
    }
  };

  const toggleSelectPlannedRow = (id: string) => {
    setSelectedPlannedIds((prev) => {
      const next = new Set(prev);
      if (next.has(id)) next.delete(id);
      else next.add(id);
      return next;
    });
  };

  const toggleSelectAllPlanned = () => {
    if (
      filteredPlanned.length > 0 &&
      filteredPlanned.every((j) => selectedPlannedIds.has(j.id))
    ) {
      setSelectedPlannedIds(new Set());
    } else {
      setSelectedPlannedIds(new Set(filteredPlanned.map((j) => j.id)));
    }
  };

  const deletableSelectedIds = useMemo(
    () =>
      caps.canWriteJournals
        ? filteredHistory
            .filter(
              (j) =>
                selectedIds.has(j.id) &&
                roleScope.canWriteJournalFor(j.className, j.subject)
            )
            .map((j) => j.id)
        : [],
    [caps.canWriteJournals, filteredHistory, selectedIds, roleScope]
  );

  const actionableSelectedPlanned = useMemo(
    () =>
      caps.canWriteJournals
        ? filteredPlanned.filter(
            (j) =>
              selectedPlannedIds.has(j.id) &&
              roleScope.canWriteJournalFor(j.className, j.subject)
          )
        : [],
    [caps.canWriteJournals, filteredPlanned, selectedPlannedIds, roleScope]
  );

  const handleBulkDelete = () => {
    if (deletableSelectedIds.length === 0) {
      onToast(
        'error',
        'Tidak ada jurnal terpilih yang dapat dihapus sesuai lingkup penugasan Anda.'
      );
      return;
    }
    const count = deletableSelectedIds.length;
    onConfirm({
      title: 'Hapus Jurnal Terpilih',
      description: `Anda yakin ingin menghapus ${count} riwayat jurnal beserta data presensinya? Tindakan ini tidak dapat dibatalkan.`,
      confirmLabel: `Hapus ${count} Jurnal`,
      danger: true,
      onConfirm: () => {
        onDeleteJournals(deletableSelectedIds);
        setSelectedIds(new Set());
        onToast('success', `${count} jurnal berhasil dihapus.`);
      },
    });
  };

  const handleBulkDeletePlanned = () => {
    if (actionableSelectedPlanned.length === 0) {
      onToast(
        'error',
        'Tidak ada rencana jurnal terpilih yang dapat dihapus sesuai lingkup penugasan Anda.'
      );
      return;
    }
    const ids = actionableSelectedPlanned.map((j) => j.id);
    onConfirm({
      title: 'Hapus Rencana Jurnal Terpilih',
      description: `Anda yakin ingin menghapus ${ids.length} rencana jurnal terpilih?`,
      confirmLabel: `Hapus ${ids.length} Rencana`,
      danger: true,
      onConfirm: () => {
        onDeleteJournals(ids);
        setSelectedPlannedIds(new Set());
        onToast('success', `${ids.length} rencana jurnal berhasil dihapus.`);
      },
    });
  };

  const handleBulkCompletePlanned = () => {
    if (actionableSelectedPlanned.length === 0) {
      onToast('error', 'Pilih minimal satu rencana jurnal untuk ditandai Terlaksana.');
      return;
    }
    const count = actionableSelectedPlanned.length;
    onConfirm({
      title: 'Tandai Rencana Jurnal Terlaksana',
      description: `Tandai ${count} rencana jurnal terpilih sebagai Terlaksana? Kehadiran siswa yang belum diisi akan otomatis diatur Hadir (H).`,
      confirmLabel: `Tandai Terlaksana (${count})`,
      onConfirm: () => {
        const updated = actionableSelectedPlanned.map(buildCompletedJournalPayload);
        onBatchUpdateJournals(updated);
        setSelectedPlannedIds(new Set());
        onToast('success', `${updated.length} rencana jurnal ditandai Terlaksana.`);
      },
    });
  };

  const handleSingleDelete = (entry: JournalEntry) => {
    if (!caps.canWriteJournals || !roleScope.canWriteJournalFor(entry.className, entry.subject)) {
      onToast('error', 'Anda tidak memiliki izin menghapus jurnal ini.');
      return;
    }
    onConfirm({
      title: isPlannedJournal(entry) ? 'Hapus Rencana Jurnal' : 'Hapus Jurnal Mengajar',
      description: `Hapus ${isPlannedJournal(entry) ? 'rencana jurnal' : 'jurnal'} "${entry.topic}" kelas ${entry.className} (${formatShortDateId(entry.date)})?`,
      confirmLabel: 'Hapus',
      danger: true,
      onConfirm: () => {
        onDeleteJournals([entry.id]);
        setSelectedIds((prev) => {
          const next = new Set(prev);
          next.delete(entry.id);
          return next;
        });
        setSelectedPlannedIds((prev) => {
          const next = new Set(prev);
          next.delete(entry.id);
          return next;
        });
        onToast('success', 'Jurnal berhasil dihapus.');
      },
    });
  };

  const handleDownloadJournalTemplate = () => {
    exportRowsToXlsx(
      'Template Jurnal',
      ['Tanggal', 'Jam Ke', 'Kelas', 'Mata Pelajaran', 'Materi Pokok', 'Kegiatan Pembelajaran', 'Status'],
      [
        [
          getTodayISO(),
          '1-2',
          classOptions[0] || 'X-A',
          settings.masterSubjects[0] || 'Matematika',
          'Persamaan Linear Dua Variabel',
          'Diskusi kelompok dan latihan soal terbimbing',
          'Direncanakan',
        ],
        [
          getTodayISO(),
          '3-4',
          classOptions[0] || 'X-A',
          settings.masterSubjects[0] || 'Matematika',
          'Sistem Pertidaksamaan Linear',
          'Presentasi hasil diskusi dan kuis singkat',
          'Terlaksana',
        ],
      ],
      'Template_Impor_Jurnal_E-Guru.xlsx'
    );
    onToast('success', 'Template Excel (.xlsx) Jurnal & Rencana Mengajar diunduh.');
  };

  const parseRawRowsToJournals = (
    rawRows: unknown[][],
    defaultStatus: JournalStatus
  ): { entries: Omit<JournalEntry, 'id' | 'createdAt'>[]; skippedScopeCount: number } => {
    const res: Omit<JournalEntry, 'id' | 'createdAt'>[] = [];
    let skippedScopeCount = 0;

    // 1. Scan top rows for explicit header row (supports files with or without "No", title rows, or reordered columns)
    let headerRowIdx = -1;
    let dateCol = -1;
    let jamCol = -1;
    let classCol = -1;
    let subjectCol = -1;
    let topicCol = -1;
    let activityCol = -1;
    let statusCol = -1;

    for (let r = 0; r < Math.min(15, rawRows.length); r += 1) {
      const row = rawRows[r] || [];
      const tokens = row.map((c) => normalizeAttText(c));
      const fDate = tokens.findIndex(
        (t) => t === 'tanggal' || t === 'tgl' || t === 'date' || t === 'tanggal pertemuan'
      );
      const fJam = tokens.findIndex(
        (t) =>
          t === 'jam' ||
          t === 'jam ke' ||
          t === 'jamke' ||
          t === 'jam-ke' ||
          t === 'jam pelajaran' ||
          t === 'jp' ||
          t.startsWith('jam ke')
      );
      const fCls = tokens.findIndex(
        (t) => t === 'kelas' || t === 'rombel' || t === 'kelas / rombel'
      );
      const fSubj = tokens.findIndex(
        (t) =>
          t === 'mata pelajaran' ||
          t === 'mapel' ||
          t === 'pelajaran' ||
          t === 'subject'
      );
      const fTopic = tokens.findIndex(
        (t) =>
          t === 'materi' ||
          t === 'materi pokok' ||
          t === 'rencana materi' ||
          t === 'pokok bahasan' ||
          t === 'topik' ||
          t === 'topic' ||
          t.includes('materi pokok')
      );
      const fAct = tokens.findIndex(
        (t) =>
          t === 'kegiatan' ||
          t === 'kegiatan pembelajaran' ||
          t === 'rencana kegiatan' ||
          t === 'aktivitas' ||
          t === 'uraian' ||
          t === 'activity' ||
          t.includes('kegiatan pembelajaran')
      );
      const fStatus = tokens.findIndex(
        (t) => t === 'status' || t === 'keterangan status'
      );

      if (fDate >= 0 && (fCls >= 0 || fSubj >= 0 || fTopic >= 0)) {
        headerRowIdx = r;
        dateCol = fDate;
        jamCol = fJam;
        classCol = fCls;
        subjectCol = fSubj;
        topicCol = fTopic;
        activityCol = fAct;
        statusCol = fStatus;
        break;
      }
    }

    const startRow = headerRowIdx >= 0 ? headerRowIdx + 1 : 0;

    for (let r = startRow; r < rawRows.length; r += 1) {
      const cols = rawRows[r] || [];
      if (cols.every((c) => String(c ?? '').trim() === '')) continue;
      const cleanAt = (i: number) => (i >= 0 && i < cols.length ? String(cols[i] ?? '').trim() : '');

      let cDate = dateCol;
      let cJam = jamCol;
      let cClass = classCol;
      let cSubj = subjectCol;
      let cTopic = topicCol;
      let cAct = activityCol;
      let cStatus = statusCol;

      if (headerRowIdx < 0) {
        // Headerless paste/upload: detect whether row starts with a leading "No" or blank column
        let detectedDateIdx = -1;
        for (let c = 0; c <= Math.min(3, cols.length - 1); c += 1) {
          if (parseStrictDateToISO(cols[c]) !== null) {
            detectedDateIdx = c;
            break;
          }
        }
        const offset = detectedDateIdx >= 0 ? detectedDateIdx : 0;
        cDate = offset;
        cJam = offset + 1;
        cClass = offset + 2;
        cSubj = offset + 3;
        cTopic = offset + 4;
        cAct = offset + 5;
        cStatus = offset + 6;
      }

      if (cols.length < 4) continue;

      const parsedDate = parseStrictDateToISO(cDate >= 0 ? cols[cDate] : '') || getTodayISO();
      const rawJam = cleanAt(cJam) || '1-2';
      const rawClass = resolveCanonicalClassName(cleanAt(cClass), classOptions);
      const rawSubjInput = cleanAt(cSubj);
      const matchedSubject = subjectOptions.find(
        (s) => s.trim().toLowerCase() === rawSubjInput.toLowerCase()
      );
      const rawSubj =
        matchedSubject ||
        rawSubjInput ||
        (caps.isGuruBk ? 'Bimbingan Konseling' : settings.masterSubjects[0] || 'Umum');
      const rawTopic = cleanAt(cTopic);
      const rawActivity = cleanAt(cAct) || '-';
      const rawStatusText = cleanAt(cStatus).toLowerCase();

      let rowStatus: JournalStatus = defaultStatus;
      if (rawStatusText) {
        if (/rencana|draft|plan|belum/.test(rawStatusText)) {
          rowStatus = 'Direncanakan';
        } else if (/terlaksana|selesai|done|sudah/.test(rawStatusText)) {
          rowStatus = 'Terlaksana';
        }
      }
      if (!rawClass || !rawTopic) continue;
      if (!caps.isAdmin && !roleScope.canWriteJournalFor(rawClass, rawSubj)) {
        skippedScopeCount += 1;
        continue;
      }

      const att: Record<string, AttendanceRecord> = {};
      getStudentsForClass(
        students,
        rawClass,
        settings.specialClassMemberships
      ).forEach((s) => {
        att[s.id] = { status: 'H', note: '' };
      });

      res.push({
        date: parsedDate,
        jamKe: rawJam,
        className: rawClass,
        subject: rawSubj,
        topic: rawTopic,
        activity: rawActivity,
        academicYear: session.academicYear,
        semester: session.semester,
        attendance: att,
        status: rowStatus,
      });
    }
    return { entries: res, skippedScopeCount };
  };

  const shiftedRepairCandidates = useMemo(() => {
    const curPeriodJournals = journals.filter(
      (j) =>
        (j.academicYear || '').trim() === (session.academicYear || '').trim() &&
        j.semester === session.semester &&
        isShiftedJournalEntry(j)
    );
    const items: { original: JournalEntry; repaired: JournalEntry }[] = [];
    curPeriodJournals.forEach((j) => {
      const repaired = buildRepairedJournalEntry(j, classOptions, subjectOptions);
      if (!repaired) return;
      if (!caps.isAdmin && !roleScope.canWriteJournalFor(repaired.className, repaired.subject)) {
        return;
      }
      const classStudents = getStudentsForClass(
        students,
        repaired.className,
        settings.specialClassMemberships
      );
      const classStudentIds = new Set(classStudents.map((s) => s.id));
      const hasMatchedAtt = Object.keys(j.attendance || {}).some((id) => classStudentIds.has(id));
      if (!isPlannedJournal(repaired) && !hasMatchedAtt && classStudents.length > 0) {
        const nextAtt: Record<string, AttendanceRecord> = { ...(j.attendance || {}) };
        classStudents.forEach((s) => {
          if (!nextAtt[s.id]) nextAtt[s.id] = { status: 'H', note: '' };
        });
        repaired.attendance = nextAtt;
      }
      items.push({ original: j, repaired });
    });
    return items;
  }, [
    journals,
    session.academicYear,
    session.semester,
    classOptions,
    subjectOptions,
    caps.isAdmin,
    roleScope,
    students,
    settings.specialClassMemberships,
  ]);

  const handleRepairShiftedJournals = () => {
    if (!caps.canWriteJournals || shiftedRepairCandidates.length === 0) return;
    const sample = shiftedRepairCandidates[0];
    onConfirm({
      title: `Perbaiki Posisi Kolom ${shiftedRepairCandidates.length} Jurnal?`,
      description: `Data impor yang bergeser 1 kolom akan dipindahkan ke kolom semestinya. Contoh baris 1: Tanggal "${formatShortDateId(sample.repaired.date)}", Jam "${sample.repaired.jamKe}", Kelas "${sample.repaired.className}", Mapel "${sample.repaired.subject}", Materi "${sample.repaired.topic}". Lanjutkan perbaikan?`,
      confirmLabel: `Ya, Perbaiki (${shiftedRepairCandidates.length})`,
      onConfirm: () => {
        onBatchUpdateJournals(shiftedRepairCandidates.map((item) => item.repaired));
        onToast(
          'success',
          `${shiftedRepairCandidates.length} jurnal berhasil diperbaiki ke kolom yang tepat.`
        );
      },
    });
  };

  const handleImportPasteJournals = () => {
    if (!caps.canWriteJournals) return;
    const lines = pasteText
      .split(/\r?\n/)
      .map((l) => l.trim())
      .filter(Boolean);
    if (lines.length === 0) {
      onToast('error', 'Tempelkan baris jurnal dari Excel/CSV terlebih dahulu.');
      return;
    }
    const matrix = lines.map((line) => {
      if (line.includes('\t')) return line.split('\t');
      if (line.includes(';')) return line.split(';');
      return line.split(',');
    });
    const { entries: parsed, skippedScopeCount } = parseRawRowsToJournals(
      matrix,
      importDefaultStatus
    );
    if (parsed.length === 0) {
      onToast(
        'error',
        skippedScopeCount > 0
          ? `${skippedScopeCount} baris berada di luar kelas/mapel penugasan Anda.`
          : 'Format tidak dikenali. Gunakan urutan: Tanggal, Jam Ke, Kelas, Mapel, Materi, Kegiatan (boleh diawali kolom No).'
      );
      return;
    }
    const plannedCount = parsed.filter((e) => e.status === 'Direncanakan').length;
    const firstSample = parsed[0];
    onConfirm({
      title: plannedCount === parsed.length ? 'Simpan Rencana Jurnal?' : 'Simpan Data Impor Jurnal?',
      description: `Ditemukan ${parsed.length} entri (${plannedCount} Direncanakan, ${parsed.length - plannedCount} Terlaksana)${
        skippedScopeCount > 0 ? ` · ${skippedScopeCount} baris di luar lingkup Anda dilewati` : ''
      }. Contoh baris 1: ${formatShortDateId(firstSample.date)} · Jam ${firstSample.jamKe} · Kelas ${firstSample.className} · ${firstSample.subject} · ${firstSample.topic}. Simpan sekarang?`,
      confirmLabel: 'Ya, Simpan',
      onConfirm: () => {
        const added = onImportJournalsBatch(parsed);
        setPasteText('');
        setShowImportBox(false);
        if (plannedCount === parsed.length) {
          setActiveSubMenu('planned');
        }
        onToast(
          'success',
          plannedCount > 0
            ? `${added} jurnal (${plannedCount} rencana/draft) berhasil diimpor.`
            : `${added} jurnal mengajar berhasil diimpor.`
        );
      },
      onCancel: () => {
        onToast('info', 'Impor jurnal mengajar dibatalkan, data belum disimpan.');
      },
    });
  };

  const handleImportJournalFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file || !caps.canWriteJournals) return;
    try {
      const buffer = await file.arrayBuffer();
      const wb = XLSX.read(buffer, { type: 'array' });
      const first = wb.SheetNames[0];
      if (!first) return;
      const rows = XLSX.utils.sheet_to_json<unknown[]>(wb.Sheets[first], {
        header: 1,
        defval: '',
      });
      const { entries: parsed, skippedScopeCount } = parseRawRowsToJournals(
        rows,
        importDefaultStatus
      );
      if (parsed.length === 0) {
        onToast(
          'error',
          skippedScopeCount > 0
            ? `${skippedScopeCount} baris pada file berada di luar kelas/mapel penugasan Anda.`
            : 'Tidak ditemukan baris jurnal yang valid pada file.'
        );
        return;
      }
      const plannedCount = parsed.filter((item) => item.status === 'Direncanakan').length;
      const firstSample = parsed[0];
      onConfirm({
        title: plannedCount === parsed.length ? 'Simpan Unggahan Rencana Jurnal?' : 'Simpan Data Impor Jurnal?',
        description: `File "${file.name}" berisi ${parsed.length} entri (${plannedCount} Direncanakan, ${parsed.length - plannedCount} Terlaksana)${
          skippedScopeCount > 0 ? ` · ${skippedScopeCount} baris di luar lingkup Anda dilewati` : ''
        }. Contoh baris 1: ${formatShortDateId(firstSample.date)} · Jam ${firstSample.jamKe} · Kelas ${firstSample.className} · ${firstSample.subject} · ${firstSample.topic}. Simpan sekarang?`,
        confirmLabel: 'Ya, Simpan',
        onConfirm: () => {
          const added = onImportJournalsBatch(parsed);
          setShowImportBox(false);
          if (plannedCount === parsed.length) {
            setActiveSubMenu('planned');
          }
          onToast(
            'success',
            plannedCount > 0
              ? `Impor "${file.name}" selesai: ${added} jurnal (${plannedCount} rencana/draft) ditambahkan.`
              : `Impor "${file.name}" selesai: ${added} jurnal ditambahkan.`
          );
        },
        onCancel: () => {
          onToast('info', `Impor file "${file.name}" dibatalkan, data belum disimpan.`);
        },
      });
    } catch {
      onToast('error', 'Gagal membaca file Excel/CSV.');
    } finally {
      if (fileInputRef.current) fileInputRef.current.value = '';
    }
  };

  const exportSourceHistory = useMemo(() => {
    if (selectedIds.size > 0) {
      const chosen = filteredHistory.filter((j) => selectedIds.has(j.id));
      if (chosen.length > 0) return chosen;
    }
    return filteredHistory;
  }, [filteredHistory, selectedIds]);

  const exportSourcePlanned = useMemo(() => {
    if (selectedPlannedIds.size > 0) {
      const chosen = filteredPlanned.filter((j) => selectedPlannedIds.has(j.id));
      if (chosen.length > 0) return chosen;
    }
    return filteredPlanned;
  }, [filteredPlanned, selectedPlannedIds]);

  const buildHistoryDataset = () => ({
    headers: ['No', 'Tanggal', 'Jam', 'Kelas', 'Mata Pelajaran', 'Materi Pokok', 'Kegiatan', 'H', 'S', 'I', 'A', 'D'],
    rows: exportSourceHistory.map((j, idx) => {
      const s = summarizeJournalRow(j);
      return [
        idx + 1,
        formatShortDateId(j.date),
        j.jamKe,
        j.className,
        j.subject,
        j.topic,
        j.activity,
        s.counts.H,
        s.counts.S,
        s.counts.I,
        s.counts.A,
        s.counts.D,
      ];
    }),
  });

  const buildPlannedDataset = () => ({
    headers: ['No', 'Tanggal', 'Jam', 'Kelas', 'Mata Pelajaran', 'Materi Pokok', 'Kegiatan Pembelajaran', 'Status'],
    rows: exportSourcePlanned.map((j, idx) => [
      idx + 1,
      formatShortDateId(j.date),
      j.jamKe,
      j.className,
      j.subject,
      j.topic,
      j.activity,
      'Direncanakan',
    ]),
  });

  // Section 3: Horizontal Ledger Data (hanya jurnal yang sudah Terlaksana)
  const ledgerJournals = useMemo(
    () =>
      ledgerClass
        ? completedJournals
            .filter(
              (j) =>
                areClassNamesEquivalent(j.className, ledgerClass) &&
                (!ledgerSubject || ledgerSubject === 'ALL' || j.subject === ledgerSubject)
            )
            .sort((a, b) => {
              const d = compareIsoDates(a.date, b.date);
              return d !== 0 ? d : a.jamKe.localeCompare(b.jamKe, 'id', { numeric: true });
            })
        : [],
    [completedJournals, ledgerClass, ledgerSubject]
  );

  const ledgerStudents = useMemo(() => {
    if (!ledgerClass) return [];
    const baseStudents = getStudentsForClass(
      students,
      ledgerClass,
      settings.specialClassMemberships
    );
    const baseIdSet = new Set(baseStudents.map((s) => s.id));
    const recordedIds = new Set<string>();
    ledgerJournals.forEach((j) => {
      Object.keys(j.attendance || {}).forEach((sid) => recordedIds.add(sid));
    });
    return students
      .filter((s) => baseIdSet.has(s.id) || recordedIds.has(s.id))
      .sort(compareStudentsByClassAndAbsent);
  }, [students, ledgerClass, ledgerJournals, settings.specialClassMemberships]);

  // Initialize / reset ledger edit buffer when underlying class/subject/journals change
  useEffect(() => {
    const initial: Record<string, Record<string, AttendanceStatus>> = {};
    ledgerJournals.forEach((j) => {
      initial[j.id] = {};
      ledgerStudents.forEach((s) => {
        initial[j.id][s.id] = j.attendance[s.id]?.status ?? 'H';
      });
    });
    setLedgerEdits(initial);
    setLedgerDirty(false);
  }, [ledgerJournals, ledgerStudents]);

  const canEditLedgerCell = (j: JournalEntry) =>
    caps.canWriteJournals && roleScope.canWriteJournalFor(j.className, j.subject);

  const LEDGER_STATUS_CYCLE: AttendanceStatus[] = ['H', 'S', 'I', 'A', 'D'];

  const handleLedgerCellChange = (journalId: string, studentId: string, rawVal: string) => {
    const targetJournal = ledgerJournals.find((j) => j.id === journalId);
    if (!targetJournal || !canEditLedgerCell(targetJournal)) return;
    const upper = rawVal.trim().toUpperCase().slice(-1);
    if (!['H', 'S', 'I', 'A', 'D'].includes(upper)) return;
    setLedgerEdits((prev) => ({
      ...prev,
      [journalId]: {
        ...(prev[journalId] || {}),
        [studentId]: upper as AttendanceStatus,
      },
    }));
    setLedgerDirty(true);
  };

  const handleCycleLedgerCell = (journalId: string, studentId: string) => {
    const targetJournal = ledgerJournals.find((j) => j.id === journalId);
    if (!targetJournal || !canEditLedgerCell(targetJournal)) return;
    const currentStatus: AttendanceStatus =
      ledgerEdits[journalId]?.[studentId] ?? targetJournal.attendance[studentId]?.status ?? 'H';
    const currentIdx = LEDGER_STATUS_CYCLE.indexOf(currentStatus);
    const nextStatus = LEDGER_STATUS_CYCLE[(currentIdx + 1) % LEDGER_STATUS_CYCLE.length];
    setLedgerEdits((prev) => ({
      ...prev,
      [journalId]: {
        ...(prev[journalId] || {}),
        [studentId]: nextStatus,
      },
    }));
    setLedgerDirty(true);
  };

  const handleSaveLedgerChanges = () => {
    if (!caps.canWriteJournals) return;
    const updated: JournalEntry[] = ledgerJournals
      .filter((j) => canEditLedgerCell(j))
      .map((j) => {
        const nextAtt: Record<string, AttendanceRecord> = { ...j.attendance };
        const editedForJournal = ledgerEdits[j.id] || {};
        ledgerStudents.forEach((s) => {
          const nextStatus = editedForJournal[s.id] ?? nextAtt[s.id]?.status ?? 'H';
          nextAtt[s.id] = {
            status: nextStatus,
            note: nextAtt[s.id]?.note ?? '',
          };
        });
        return { ...j, attendance: nextAtt };
      });
    if (updated.length === 0) {
      onToast('error', 'Tidak ada pertemuan yang dapat diubah sesuai lingkup penugasan Anda.');
      return;
    }
    onBatchUpdateJournals(updated);
    setLedgerDirty(false);
    onToast('success', `Perubahan leger kehadiran kelas ${ledgerClass} berhasil disimpan.`);
  };

  const confirmDiscardLedgerIfDirty = (onProceed: () => void) => {
    if (!ledgerDirty) {
      onProceed();
      return;
    }
    onConfirm({
      title: 'Perubahan Presensi Belum Disimpan',
      description:
        'Ada perubahan status kehadiran di leger yang belum disimpan. Jika Anda berpindah sekarang, perubahan tersebut akan hilang.',
      confirmLabel: 'Abaikan Perubahan',
      cancelLabel: 'Tetap di Sini',
      danger: true,
      onConfirm: () => {
        setLedgerDirty(false);
        onProceed();
      },
    });
  };

  const formSummary = useMemo(() => {
    const counts: Record<AttendanceStatus, number> = { H: 0, S: 0, I: 0, A: 0, D: 0 };
    studentsInSelectedClass.forEach((s) => {
      const st = attendanceMap[s.id]?.status ?? 'H';
      counts[st] += 1;
    });
    return counts;
  }, [studentsInSelectedClass, attendanceMap]);

  // --- Attendance Import (Single & Multi-Class) + Move/Copy Class Logic ---
  const periodStudents = useMemo(
    () => getStudentsForPeriod(students, settings, session.academicYear, session.semester),
    [students, settings, session.academicYear, session.semester]
  );

  const studentsByClassMap = useMemo(() => {
    const map = new Map<string, Student[]>();
    classOptions.forEach((cls) => {
      map.set(
        cls,
        getStudentsForClass(periodStudents, cls, settings.specialClassMemberships).sort(
          compareStudentsByClassAndAbsent
        )
      );
    });
    return map;
  }, [classOptions, periodStudents, settings.specialClassMemberships]);

  const singleAttClassSubjects = useMemo(() => {
    if (!singleAttClass) return subjectOptions;
    const matched = resolveSubjectForClass(singleAttClass, '').matchedSubjects;
    if (matched.length > 0 && !caps.isAdmin) return matched;
    return subjectOptions;
  }, [singleAttClass, subjectOptions, caps.isAdmin, teachers, schedules, session.academicYear, session.semester]);

  const singleAttStudents = useMemo(
    () => (singleAttClass ? studentsByClassMap.get(singleAttClass) || [] : []),
    [singleAttClass, studentsByClassMap]
  );

  const singleAttExistingLedgerJournals = useMemo(() => {
    if (!singleAttClass) return [];
    const subjLower = singleAttSubject.trim().toLowerCase();
    return completedJournals.filter(
      (j) =>
        areClassNamesEquivalent(j.className, singleAttClass) &&
        (!subjLower || j.subject.trim().toLowerCase() === subjLower)
    );
  }, [completedJournals, singleAttClass, singleAttSubject]);

  const openSingleAttImportModal = () => {
    const initialCls = ledgerClass || historyClassFilter && historyClassFilter !== 'ALL' ? (ledgerClass || historyClassFilter) : classOptions[0] || '';
    const resolved = initialCls
      ? resolveSubjectForClass(initialCls, ledgerSubject && ledgerSubject !== 'ALL' ? ledgerSubject : '')
      : { nextSubject: subjectOptions[0] || '' };
    setSingleAttClass(initialCls);
    setSingleAttSubject(resolved.nextSubject || subjectOptions[0] || '');
    setSingleAttDate(getTodayISO());
    setSingleAttJamKe('1-2');
    setSingleAttTopic('');
    setSingleAttPasteText('');
    setSingleAttImportOpen(true);
  };

  const handleDownloadSingleAttTemplate = (
    overrideClass?: string,
    overrideSubject?: string,
    overrideMode?: 'single' | 'ledger'
  ) => {
    const cls = overrideClass ?? singleAttClass;
    const subj = overrideSubject ?? singleAttSubject;
    const mode = overrideMode ?? singleAttMode;
    if (!cls) {
      onToast('error', 'Pilih Kelas terlebih dahulu sebelum mengunduh template.');
      return;
    }
    const clsStudents = studentsByClassMap.get(cls) || [];
    const subjLabel = subj && subj !== 'ALL' ? subj : subjectOptions[0] || 'Mapel';

    if (mode === 'ledger') {
      const matchingJournals = completedJournals.filter(
        (j) =>
          areClassNamesEquivalent(j.className, cls) &&
          (!subj || subj === 'ALL' || j.subject.trim().toLowerCase() === subj.trim().toLowerCase())
      );
      const colDefs =
        matchingJournals.length > 0
          ? matchingJournals.map((j) => ({
              header: `${j.date} · Jam ${j.jamKe || '1-2'} (${j.subject})`,
              journal: j,
            }))
          : [
              { header: `${getTodayISO()} · Jam 1-2 (${subjLabel})`, journal: null as JournalEntry | null },
              { header: `${getTodayISO()} · Jam 3-4 (${subjLabel})`, journal: null as JournalEntry | null },
            ];
      const headers = ['No', 'NIS', 'NISN', 'Nama Siswa', ...colDefs.map((c) => c.header)];
      const rows: (string | number)[][] =
        clsStudents.length > 0
          ? clsStudents.map((st, idx) => [
              idx + 1,
              st.nis,
              st.nisn || '',
              st.name,
              ...colDefs.map((c) => (c.journal ? c.journal.attendance[st.id]?.status ?? 'H' : 'H')),
            ])
          : [[1, '25001', '0091234501', 'Contoh Siswa', ...colDefs.map(() => 'H')]];

      downloadStyledAttendanceTemplateXlsx({
        sheetName: `Kehadiran ${cls}`,
        headers,
        rows,
        colWidths: [6, 14, 16, 30, ...colDefs.map(() => 24)],
        filename: `Template_Leger_Kehadiran_${sanitizeAttFilePart(cls)}_${sanitizeAttFilePart(subjLabel)}.xlsx`,
        guideRows: [
          ['Panduan Impor Leger Kehadiran', ''],
          ['Kelas / Mapel', `${cls} · ${subjLabel}`],
          ['Tahun Ajaran / Semester', `${session.academicYear} · Semester ${session.semester}`],
          ['Kode Status yang Didukung', 'H (Hadir), S (Sakit), I (Izin), A (Alpa), D (Dispen) — boleh huruf kecil atau kata lengkap'],
          ['Format Kolom Tanggal', 'Gunakan YYYY-MM-DD (mis. 2026-12-13) atau YYYY-MM-DD · Jam 1-2 (Nama Mapel)'],
          ['Sel Kosong', 'Sel yang dikosongkan tidak menimpa status kehadiran yang sudah tersimpan.'],
        ],
      });
      onToast('success', `Template Leger Kehadiran kelas ${cls} berhasil diunduh.`);
      return;
    }

    const headers = ['No', 'NIS', 'NISN', 'Nama Siswa', 'Status (H/S/I/A/D)', 'Keterangan'];
    const existingOnDate = completedJournals.find(
      (j) =>
        areClassNamesEquivalent(j.className, cls) &&
        j.date === singleAttDate &&
        (!subj || subj === 'ALL' || j.subject.trim().toLowerCase() === subj.trim().toLowerCase())
    );
    const rows: (string | number)[][] =
      clsStudents.length > 0
        ? clsStudents.map((st, idx) => [
            idx + 1,
            st.nis,
            st.nisn || '',
            st.name,
            existingOnDate ? existingOnDate.attendance[st.id]?.status ?? 'H' : 'H',
            existingOnDate ? existingOnDate.attendance[st.id]?.note ?? '' : '',
          ])
        : [[1, '25001', '0091234501', 'Contoh Siswa', 'H', '']];

    downloadStyledAttendanceTemplateXlsx({
      sheetName: `Presensi ${cls}`,
      headers,
      rows,
      colWidths: [6, 14, 16, 30, 20, 32],
      filename: `Template_Kehadiran_${sanitizeAttFilePart(cls)}_${sanitizeAttFilePart(subjLabel)}_${singleAttDate}.xlsx`,
      guideRows: [
        ['Panduan Impor Kehadiran 1 Pertemuan', ''],
        ['Kelas / Mapel', `${cls} · ${subjLabel}`],
        ['Tanggal / Jam Ke', `${singleAttDate} · Jam ${singleAttJamKe || '1-2'}`],
        ['Kode Status yang Didukung', 'H (Hadir), S (Sakit), I (Izin), A (Alpa), D (Dispen)'],
        ['Identitas Siswa', 'Siswa dicocokkan melalui NIS, NISN, atau Nama Siswa.'],
      ],
    });
    onToast('success', `Template Kehadiran kelas ${cls} berhasil diunduh.`);
  };

  const applySingleClassAttendanceRows = (rawRows: unknown[][], sourceLabel?: string) => {
    if (!singleAttClass) {
      onToast('error', 'Pilih Kelas terlebih dahulu.');
      return;
    }
    const cleanSubject = singleAttSubject.trim() || subjectOptions[0] || '';
    if (!cleanSubject) {
      onToast('error', 'Pilih Mata Pelajaran terlebih dahulu.');
      return;
    }
    if (!caps.isAdmin && !roleScope.canWriteJournalFor(singleAttClass, cleanSubject)) {
      onToast('error', `Anda tidak memiliki akses menulis kehadiran ${cleanSubject} di kelas ${singleAttClass}.`);
      return;
    }
    if (singleAttStudents.length === 0) {
      onToast('error', `Belum ada siswa terdaftar di kelas ${singleAttClass}.`);
      return;
    }

    if (singleAttMode === 'ledger') {
      const { columns, entriesByCol, totalStatuses, skippedInvalid, noMatchingCols } =
        parseLedgerAttendanceRows(rawRows, singleAttStudents, session.academicYear);
      if (noMatchingCols) {
        onToast('error', 'Kolom tanggal pertemuan (YYYY-MM-DD atau DD/MM/YYYY) tidak ditemukan. Gunakan Template Leger Kehadiran.');
        return;
      }
      if (totalStatuses === 0) {
        onToast(
          'error',
          skippedInvalid > 0
            ? 'Format status kehadiran tidak valid. Gunakan H, S, I, A, atau D.'
            : 'Tidak ada status kehadiran siswa yang cocok pada file/teks tersebut.'
        );
        return;
      }
      const sessionsToSave: AttendanceImportSessionInput[] = [];
      columns.forEach((col) => {
        const attMap = entriesByCol.get(col.colIdx) || {};
        if (Object.keys(attMap).length === 0) return;
        const resolvedSubj =
          col.subjectHint &&
          (caps.isAdmin || roleScope.canWriteJournalFor(singleAttClass, col.subjectHint))
            ? col.subjectHint
            : cleanSubject;
        sessionsToSave.push({
          date: col.date,
          jamKe: col.jamKe || singleAttJamKe || '1-2',
          className: singleAttClass,
          subject: resolvedSubj,
          topic: singleAttTopic.trim() || 'Pertemuan KBM',
          status: 'Terlaksana',
          attendance: attMap,
        });
      });

      if (sessionsToSave.length === 0) {
        onToast('error', 'Tidak ada sesi pertemuan valid yang siap diimpor.');
        return;
      }

      onConfirm({
        title: 'Simpan Impor Leger Kehadiran?',
        description: `Ditemukan ${totalStatuses} status kehadiran pada ${sessionsToSave.length} pertemuan untuk kelas ${singleAttClass}${sourceLabel ? ` dari ${sourceLabel}` : ''}.${skippedInvalid > 0 ? ` (${skippedInvalid} sel tidak valid dilewati.)` : ''} Simpan sekarang?`,
        confirmLabel: 'Ya, Simpan Kehadiran',
        onConfirm: () => {
          const res = onImportAttendanceBatch(sessionsToSave);
          setSingleAttImportOpen(false);
          setSingleAttPasteText('');
          setLedgerClass(singleAttClass);
          setLedgerSubject(cleanSubject);
          setActiveSubMenu('ledger');
          onToast(
            'success',
            `Impor selesai: ${res.totalStudentStatuses} status kehadiran pada ${res.updatedCount + res.createdCount} pertemuan kelas ${singleAttClass} disimpan.`
          );
        },
        onCancel: () => {
          onToast('info', 'Impor kehadiran dibatalkan.');
        },
      });
      return;
    }

    if (!singleAttDate) {
      onToast('error', 'Pilih Tanggal Pertemuan terlebih dahulu.');
      return;
    }

    const { items, skippedInvalid } = parseSingleMeetingAttendanceRows(rawRows, singleAttStudents);
    if (items.length === 0) {
      onToast(
        'error',
        skippedInvalid > 0
          ? 'Format status tidak valid. Gunakan kode H, S, I, A, atau D.'
          : 'Tidak ada baris siswa & status kehadiran yang cocok.'
      );
      return;
    }

    const attMap: Record<string, AttendanceRecord> = {};
    items.forEach(({ student, status, note }) => {
      attMap[student.id] = { status, note };
    });
    const sessionInput: AttendanceImportSessionInput = {
      date: normalizeDateToISO(singleAttDate, getTodayISO()),
      jamKe: singleAttJamKe.trim() || '1-2',
      className: singleAttClass,
      subject: cleanSubject,
      topic: singleAttTopic.trim() || 'Pertemuan KBM',
      status: 'Terlaksana',
      attendance: attMap,
    };

    onConfirm({
      title: 'Simpan Impor Kehadiran?',
      description: `Ditemukan ${items.length} status kehadiran siswa kelas ${singleAttClass} (${cleanSubject} · ${formatShortDateId(sessionInput.date)})${sourceLabel ? ` dari ${sourceLabel}` : ''}.${skippedInvalid > 0 ? ` (${skippedInvalid} baris tidak valid dilewati.)` : ''} Simpan sekarang?`,
      confirmLabel: 'Ya, Simpan Kehadiran',
      onConfirm: () => {
        const res = onImportAttendanceBatch([sessionInput]);
        setSingleAttImportOpen(false);
        setSingleAttPasteText('');
        setLedgerClass(singleAttClass);
        setLedgerSubject(cleanSubject);
        setActiveSubMenu('ledger');
        onToast(
          'success',
          `${res.totalStudentStatuses} status kehadiran kelas ${singleAttClass} berhasil diimpor.`
        );
      },
      onCancel: () => {
        onToast('info', 'Impor kehadiran dibatalkan.');
      },
    });
  };

  const handleSingleAttImportFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const buffer = await file.arrayBuffer();
      const wb = XLSX.read(buffer, { type: 'array' });
      const dataSheet =
        wb.SheetNames.find((n) => normalizeAttText(n) !== 'panduan impor') || wb.SheetNames[0];
      if (!dataSheet) return;
      const rows = XLSX.utils.sheet_to_json<unknown[]>(wb.Sheets[dataSheet], {
        header: 1,
        defval: '',
      });
      applySingleClassAttendanceRows(rows, `"${file.name}"`);
    } catch {
      onToast('error', 'Gagal membaca file Excel/CSV.');
    } finally {
      if (singleAttFileInputRef.current) singleAttFileInputRef.current.value = '';
    }
  };

  // Multi-Class Attendance Import Helpers
  const multiAttEditableClasses = useMemo(() => {
    if (!multiAttSubject) return classOptions;
    return classOptions.filter(
      (cls) => caps.isAdmin || roleScope.canWriteJournalFor(cls, multiAttSubject)
    );
  }, [classOptions, multiAttSubject, caps.isAdmin, roleScope]);

  const multiAttActiveSelectedClasses = useMemo(() => {
    const allowedSet = new Set(multiAttEditableClasses);
    return multiAttSelectedClasses.filter((cls) => allowedSet.has(cls));
  }, [multiAttSelectedClasses, multiAttEditableClasses]);

  const openMultiAttImportModal = () => {
    const initSubject =
      (ledgerSubject && ledgerSubject !== 'ALL' ? ledgerSubject : '') ||
      (subject && subjectOptions.includes(subject) ? subject : '') ||
      subjectOptions[0] ||
      '';
    const editable = classOptions.filter(
      (cls) => !initSubject || caps.isAdmin || roleScope.canWriteJournalFor(cls, initSubject)
    );
    setMultiAttSubject(initSubject);
    setMultiAttDate(getTodayISO());
    setMultiAttJamKe('1-2');
    setMultiAttTopic('');
    setMultiAttSelectedClasses(editable);
    setMultiAttPasteText('');
    setMultiAttImportOpen(true);
  };

  const handleMultiAttSubjectChange = (nextSubj: string) => {
    setMultiAttSubject(nextSubj);
    const editable = classOptions.filter(
      (cls) => !nextSubj || caps.isAdmin || roleScope.canWriteJournalFor(cls, nextSubj)
    );
    setMultiAttSelectedClasses(editable);
  };

  const toggleMultiAttClass = (cls: string) => {
    setMultiAttSelectedClasses((prev) =>
      prev.includes(cls) ? prev.filter((c) => c !== cls) : [...prev, cls].sort(compareClassNames)
    );
  };

  const handleDownloadMultiAttTemplate = () => {
    if (!multiAttSubject) {
      onToast('error', 'Pilih Mata Pelajaran terlebih dahulu.');
      return;
    }
    if (multiAttActiveSelectedClasses.length === 0) {
      onToast('error', 'Pilih minimal 1 kelas untuk membuat template.');
      return;
    }
    const classesSummary = multiAttActiveSelectedClasses.join(', ');

    if (multiAttMode === 'ledger') {
      const colHeaderSet = new Map<string, string>();
      completedJournals
        .filter(
          (j) =>
            multiAttActiveSelectedClasses.some((c) => areClassNamesEquivalent(c, j.className)) &&
            j.subject.trim().toLowerCase() === multiAttSubject.trim().toLowerCase()
        )
        .forEach((j) => {
          const key = `${j.date}__${j.jamKe || '1-2'}`;
          if (!colHeaderSet.has(key)) {
            colHeaderSet.set(key, `${j.date} · Jam ${j.jamKe || '1-2'}`);
          }
        });
      const dateHeaders =
        colHeaderSet.size > 0
          ? Array.from(colHeaderSet.entries()).map(([key, label]) => ({ key, label }))
          : [
              { key: `${getTodayISO()}__1-2`, label: `${getTodayISO()} · Jam 1-2` },
              { key: `${getTodayISO()}__3-4`, label: `${getTodayISO()} · Jam 3-4` },
            ];
      const headers = ['No', 'Kelas', 'NIS', 'NISN', 'Nama Siswa', ...dateHeaders.map((d) => d.label)];
      const rows: (string | number)[][] = [];
      let rowNo = 1;
      multiAttActiveSelectedClasses.forEach((cls) => {
        const pool = studentsByClassMap.get(cls) || [];
        pool.forEach((st) => {
          const vals = dateHeaders.map((dh) => {
            const [dIso, dJam] = dh.key.split('__');
            const found = completedJournals.find(
              (j) =>
                areClassNamesEquivalent(j.className, cls) &&
                j.date === dIso &&
                j.subject.trim().toLowerCase() === multiAttSubject.trim().toLowerCase() &&
                (j.jamKe || '1-2') === dJam
            );
            return found ? found.attendance[st.id]?.status ?? 'H' : 'H';
          });
          rows.push([rowNo++, cls, st.nis, st.nisn || '', st.name, ...vals]);
        });
      });
      const finalRows =
        rows.length > 0
          ? rows
          : [[1, multiAttActiveSelectedClasses[0] || 'X-A', '25001', '0091234501', 'Contoh Siswa', ...dateHeaders.map(() => 'H')]];
      downloadStyledAttendanceTemplateXlsx({
        sheetName: 'Semua Kelas',
        headers,
        rows: finalRows,
        colWidths: [6, 12, 14, 16, 30, ...dateHeaders.map(() => 22)],
        filename: `Template_Leger_Kehadiran_Multi_Kelas_${sanitizeAttFilePart(multiAttSubject)}_${multiAttActiveSelectedClasses.length}Kelas.xlsx`,
        guideRows: [
          ['Panduan Impor Leger Kehadiran Banyak Kelas', ''],
          ['Mata Pelajaran', multiAttSubject],
          ['Daftar Kelas', classesSummary],
          ['Tahun Ajaran / Semester', `${session.academicYear} · Semester ${session.semester}`],
          ['Kode Status yang Didukung', 'H (Hadir), S (Sakit), I (Izin), A (Alpa), D (Dispen)'],
          ['Format Workbook', 'Bisa langsung isi di sheet "Semua Kelas" (kolom Kelas), atau unggah file multi-sheet dengan nama sheet sesuai nama kelas.'],
        ],
      });
      onToast('success', `Template Leger Kehadiran ${multiAttActiveSelectedClasses.length} kelas diunduh.`);
      return;
    }

    const headers = ['No', 'Kelas', 'NIS', 'NISN', 'Nama Siswa', 'Status (H/S/I/A/D)', 'Keterangan'];
    const rows: (string | number)[][] = [];
    let rowNo = 1;
    multiAttActiveSelectedClasses.forEach((cls) => {
      const pool = studentsByClassMap.get(cls) || [];
      const existing = completedJournals.find(
        (j) =>
          areClassNamesEquivalent(j.className, cls) &&
          j.date === multiAttDate &&
          j.subject.trim().toLowerCase() === multiAttSubject.trim().toLowerCase()
      );
      pool.forEach((st) => {
        rows.push([
          rowNo++,
          cls,
          st.nis,
          st.nisn || '',
          st.name,
          existing ? existing.attendance[st.id]?.status ?? 'H' : 'H',
          existing ? existing.attendance[st.id]?.note ?? '' : '',
        ]);
      });
    });
    const finalRows =
      rows.length > 0
        ? rows
        : [[1, multiAttActiveSelectedClasses[0] || 'X-A', '25001', '0091234501', 'Contoh Siswa', 'H', '']];

    downloadStyledAttendanceTemplateXlsx({
      sheetName: 'Semua Kelas',
      headers,
      rows: finalRows,
      colWidths: [6, 12, 14, 16, 30, 20, 30],
      filename: `Template_Kehadiran_Multi_Kelas_${sanitizeAttFilePart(multiAttSubject)}_${multiAttDate}_${multiAttActiveSelectedClasses.length}Kelas.xlsx`,
      guideRows: [
        ['Panduan Impor Kehadiran Banyak Kelas', ''],
        ['Mata Pelajaran', multiAttSubject],
        ['Tanggal / Jam Ke', `${multiAttDate} · Jam ${multiAttJamKe || '1-2'}`],
        ['Daftar Kelas', classesSummary],
        ['Kode Status yang Didukung', 'H (Hadir), S (Sakit), I (Izin), A (Alpa), D (Dispen)'],
        ['Format Workbook', 'Bisa langsung isi di sheet "Semua Kelas" (kolom Kelas), atau unggah file multi-sheet dengan nama sheet sesuai nama kelas.'],
      ],
    });
    onToast('success', `Template Kehadiran ${multiAttActiveSelectedClasses.length} kelas diunduh.`);
  };

  const applyMultiClassAttendanceSheets = (
    sheets: { sheetName: string; rows: unknown[][] }[],
    sourceLabel?: string
  ) => {
    if (!multiAttSubject) {
      onToast('error', 'Pilih Mata Pelajaran terlebih dahulu.');
      return;
    }
    if (multiAttEditableClasses.length === 0) {
      onToast('error', 'Tidak ada kelas yang dapat diisi pada mata pelajaran ini.');
      return;
    }
    const preferredClasses =
      multiAttActiveSelectedClasses.length > 0
        ? multiAttActiveSelectedClasses
        : multiAttEditableClasses;

    if (multiAttMode === 'ledger') {
      const sessionMap = new Map<string, AttendanceImportSessionInput>();
      let skippedInvalid = 0;
      let skippedForbidden = 0;
      let totalStatuses = 0;
      let sawMatchingHeader = false;

      sheets.forEach(({ sheetName, rows }) => {
        if (normalizeAttText(sheetName) === 'panduan impor') return;
        const sheetClass = resolveAttClassFromToken(sheetName, classOptions);

        let headerRowIdx = -1;
        let classCol = -1;
        let nisCol = -1;
        let nisnCol = -1;
        let nameCol = -1;
        let dateCols: { colIdx: number; date: string; jamKe?: string; subjectHint?: string; rawHeader: string }[] = [];

        for (let r = 0; r < Math.min(8, rows.length); r += 1) {
          const row = rows[r] || [];
          const tokens = row.map((c) => normalizeAttText(c));
          const fCls = tokens.findIndex((t) => t === 'kelas' || t === 'rombel');
          const fNis = tokens.findIndex((t) => t === 'nis' || t === 'no induk');
          const fNisn = tokens.findIndex((t) => t === 'nisn');
          const fName = tokens.findIndex((t) => t === 'nama' || t === 'nama siswa');
          const dCols: { colIdx: number; date: string; jamKe?: string; subjectHint?: string; rawHeader: string }[] = [];
          row.forEach((cell, cIdx) => {
            const p = parseAttendanceDateHeader(cell, session.academicYear);
            if (p) dCols.push({ colIdx: cIdx, ...p });
          });
          if ((fCls >= 0 || fNis >= 0 || fNisn >= 0 || fName >= 0) && dCols.length > 0) {
            headerRowIdx = r;
            classCol = fCls;
            nisCol = fNis;
            nisnCol = fNisn;
            nameCol = fName;
            dateCols = dCols;
            sawMatchingHeader = true;
            break;
          }
        }
        if (headerRowIdx < 0 || dateCols.length === 0) return;

        for (let r = headerRowIdx + 1; r < rows.length; r += 1) {
          const cols = rows[r] || [];
          if (cols.every((c) => String(c ?? '').trim() === '')) continue;

          let resolvedClass =
            classCol >= 0 ? resolveAttClassFromToken(cols[classCol], classOptions) : sheetClass;
          let matchedStudent: Student | undefined;

          if (resolvedClass) {
            const pool = studentsByClassMap.get(resolvedClass) || [];
            matchedStudent = findStudentByAttTokens(
              pool,
              nisCol >= 0 ? cols[nisCol] : '',
              nisnCol >= 0 ? cols[nisnCol] : '',
              nameCol >= 0 ? cols[nameCol] : ''
            );
          } else {
            for (const candCls of preferredClasses) {
              const pool = studentsByClassMap.get(candCls) || [];
              const found = findStudentByAttTokens(
                pool,
                nisCol >= 0 ? cols[nisCol] : '',
                nisnCol >= 0 ? cols[nisnCol] : '',
                nameCol >= 0 ? cols[nameCol] : ''
              );
              if (found) {
                resolvedClass = candCls;
                matchedStudent = found;
                break;
              }
            }
          }

          if (!resolvedClass || !matchedStudent) continue;
          if (!multiAttEditableClasses.includes(resolvedClass)) {
            skippedForbidden += 1;
            continue;
          }

          dateCols.forEach((dc) => {
            const parsed = parseAttendanceStatusCell(cols[dc.colIdx]);
            if (parsed === 'invalid') {
              skippedInvalid += 1;
              return;
            }
            if (!parsed) return;
            const subj =
              dc.subjectHint &&
              (caps.isAdmin || roleScope.canWriteJournalFor(resolvedClass!, dc.subjectHint))
                ? dc.subjectHint
                : multiAttSubject;
            const jam = dc.jamKe || multiAttJamKe || '1-2';
            const sKey = `${resolvedClass}__${dc.date}__${jam}__${subj.toLowerCase()}`;
            if (!sessionMap.has(sKey)) {
              sessionMap.set(sKey, {
                date: dc.date,
                jamKe: jam,
                className: resolvedClass!,
                subject: subj,
                topic: multiAttTopic.trim() || 'Pertemuan KBM',
                status: 'Terlaksana',
                attendance: {},
              });
            }
            sessionMap.get(sKey)!.attendance[matchedStudent!.id] = { status: parsed, note: '' };
            totalStatuses += 1;
          });
        }
      });

      if (!sawMatchingHeader) {
        onToast('error', 'Header kolom tanggal tidak ditemukan. Unduh template banyak kelas terlebih dahulu.');
        return;
      }
      const sessions = Array.from(sessionMap.values());
      if (sessions.length === 0 || totalStatuses === 0) {
        onToast(
          'error',
          skippedInvalid > 0
            ? 'Format status tidak valid. Gunakan H, S, I, A, atau D.'
            : skippedForbidden > 0
            ? 'Semua baris berasal dari kelas di luar wewenang Anda.'
            : 'Tidak ada data kehadiran yang cocok untuk kelas yang dipilih.'
        );
        return;
      }

      const classList = Array.from(new Set(sessions.map((s) => s.className))).sort(compareClassNames);
      onConfirm({
        title: 'Simpan Impor Leger Banyak Kelas?',
        description: `Ditemukan ${totalStatuses} status kehadiran pada ${sessions.length} pertemuan di ${classList.length} kelas (${classList.join(', ')})${sourceLabel ? ` dari ${sourceLabel}` : ''}.${skippedForbidden > 0 ? ` (${skippedForbidden} baris di luar wewenang dilewati.)` : ''} Simpan sekarang?`,
        confirmLabel: 'Ya, Simpan Semua Kelas',
        onConfirm: () => {
          const res = onImportAttendanceBatch(sessions);
          setMultiAttImportOpen(false);
          setMultiAttPasteText('');
          if (classList[0]) {
            setLedgerClass(classList[0]);
            setLedgerSubject(multiAttSubject);
            setActiveSubMenu('ledger');
          }
          onToast(
            'success',
            `${res.totalStudentStatuses} status kehadiran pada ${res.updatedCount + res.createdCount} pertemuan (${classList.length} kelas) disimpan.`
          );
        },
        onCancel: () => {
          onToast('info', 'Impor kehadiran banyak kelas dibatalkan.');
        },
      });
      return;
    }

    if (!multiAttDate) {
      onToast('error', 'Pilih Tanggal Pertemuan terlebih dahulu.');
      return;
    }
    const attByClass = new Map<string, Record<string, AttendanceRecord>>();
    let skippedInvalid = 0;
    let skippedForbidden = 0;
    let totalStatuses = 0;

    sheets.forEach(({ sheetName, rows }) => {
      if (normalizeAttText(sheetName) === 'panduan impor') return;
      const sheetClass = resolveAttClassFromToken(sheetName, classOptions);

      let headerRowIdx = -1;
      let classCol = -1;
      let nisCol = -1;
      let nisnCol = -1;
      let nameCol = -1;
      let statusCol = -1;
      let noteCol = -1;

      for (let r = 0; r < Math.min(8, rows.length); r += 1) {
        const row = rows[r] || [];
        const tokens = row.map((c) => normalizeAttText(c));
        const fCls = tokens.findIndex((t) => t === 'kelas' || t === 'rombel');
        const fNis = tokens.findIndex((t) => t === 'nis' || t === 'no induk');
        const fNisn = tokens.findIndex((t) => t === 'nisn');
        const fName = tokens.findIndex((t) => t === 'nama' || t === 'nama siswa');
        const fStatus = tokens.findIndex(
          (t) =>
            t === 'status' ||
            t.startsWith('status ') ||
            t === 'kehadiran' ||
            t === 'presensi'
        );
        const fNote = tokens.findIndex(
          (t) => t === 'keterangan' || t === 'catatan' || t === 'note'
        );
        if (fCls >= 0 || fNis >= 0 || fNisn >= 0 || fName >= 0) {
          headerRowIdx = r;
          classCol = fCls;
          nisCol = fNis;
          nisnCol = fNisn;
          nameCol = fName;
          statusCol = fStatus;
          noteCol = fNote;
          break;
        }
      }

      const startRow = headerRowIdx >= 0 ? headerRowIdx + 1 : 0;
      for (let r = startRow; r < rows.length; r += 1) {
        const cols = rows[r] || [];
        if (cols.every((c) => String(c ?? '').trim() === '')) continue;

        let resolvedClass =
          headerRowIdx >= 0 && classCol >= 0
            ? resolveAttClassFromToken(cols[classCol], classOptions)
            : sheetClass;
        let student: Student | undefined;
        let rawStatus: unknown;
        let rawNote: unknown;

        if (headerRowIdx >= 0) {
          if (resolvedClass) {
            const pool = studentsByClassMap.get(resolvedClass) || [];
            student = findStudentByAttTokens(
              pool,
              nisCol >= 0 ? cols[nisCol] : '',
              nisnCol >= 0 ? cols[nisnCol] : '',
              nameCol >= 0 ? cols[nameCol] : ''
            );
          } else {
            for (const candCls of preferredClasses) {
              const pool = studentsByClassMap.get(candCls) || [];
              const found = findStudentByAttTokens(
                pool,
                nisCol >= 0 ? cols[nisCol] : '',
                nisnCol >= 0 ? cols[nisnCol] : '',
                nameCol >= 0 ? cols[nameCol] : ''
              );
              if (found) {
                resolvedClass = candCls;
                student = found;
                break;
              }
            }
          }
          if (!resolvedClass || !student) continue;
          const lastIdIdx = Math.max(classCol, nisCol, nisnCol, nameCol);
          rawStatus = statusCol >= 0 ? cols[statusCol] : cols[lastIdIdx + 1];
          rawNote = noteCol >= 0 ? cols[noteCol] : cols[(statusCol >= 0 ? statusCol : lastIdIdx + 1) + 1];
        } else {
          let idIdx = -1;
          for (let c = 0; c < Math.min(4, cols.length); c += 1) {
            const maybeCls = resolveAttClassFromToken(cols[c], classOptions);
            if (maybeCls && !resolvedClass) {
              resolvedClass = maybeCls;
              continue;
            }
            const poolToScan = resolvedClass
              ? studentsByClassMap.get(resolvedClass) || []
              : [];
            if (poolToScan.length > 0) {
              const found = findStudentByAttTokens(poolToScan, cols[c], cols[c], cols[c]);
              if (found) {
                student = found;
                idIdx = c;
                break;
              }
            } else {
              for (const candCls of preferredClasses) {
                const found = findStudentByAttTokens(
                  studentsByClassMap.get(candCls) || [],
                  cols[c],
                  cols[c],
                  cols[c]
                );
                if (found) {
                  resolvedClass = candCls;
                  student = found;
                  idIdx = c;
                  break;
                }
              }
              if (student) break;
            }
          }
          if (!resolvedClass || !student || idIdx < 0) continue;
          let valIdx = idIdx + 1;
          while (valIdx < cols.length) {
            const tok = String(cols[valIdx] ?? '').trim();
            const tokLower = tok.toLowerCase();
            if (
              normalizeAttText(tok) === normalizeAttText(student.name) ||
              tokLower === student.nis.toLowerCase() ||
              (student.nisn && tokLower === student.nisn.toLowerCase())
            ) {
              valIdx += 1;
            } else {
              break;
            }
          }
          rawStatus = cols[valIdx];
          rawNote = cols[valIdx + 1];
        }

        if (!multiAttEditableClasses.includes(resolvedClass)) {
          skippedForbidden += 1;
          continue;
        }
        const parsed = parseAttendanceStatusCell(rawStatus);
        if (parsed === 'invalid') {
          skippedInvalid += 1;
          continue;
        }
        if (!parsed) continue;
        if (!attByClass.has(resolvedClass)) attByClass.set(resolvedClass, {});
        attByClass.get(resolvedClass)![student.id] = {
          status: parsed,
          note: String(rawNote ?? '').trim().slice(0, 300),
        };
        totalStatuses += 1;
      }
    });

    const sessions: AttendanceImportSessionInput[] = Array.from(attByClass.entries())
      .sort(([a], [b]) => compareClassNames(a, b))
      .map(([cls, attMap]) => ({
        date: normalizeDateToISO(multiAttDate, getTodayISO()),
        jamKe: multiAttJamKe.trim() || '1-2',
        className: cls,
        subject: multiAttSubject,
        topic: multiAttTopic.trim() || 'Pertemuan KBM',
        status: 'Terlaksana',
        attendance: attMap,
      }));

    if (sessions.length === 0 || totalStatuses === 0) {
      onToast(
        'error',
        skippedInvalid > 0
          ? 'Format status tidak valid. Gunakan kode H, S, I, A, atau D.'
          : skippedForbidden > 0
          ? 'Semua baris berasal dari kelas di luar wewenang Anda.'
          : 'Tidak ada baris kehadiran yang cocok dengan siswa pada kelas yang dipilih.'
      );
      return;
    }

    const summaryStr = sessions
      .map((s) => `${s.className}: ${Object.keys(s.attendance).length}`)
      .join(', ');
    onConfirm({
      title: 'Simpan Impor Kehadiran Banyak Kelas?',
      description: `Ditemukan ${totalStatuses} status kehadiran di ${sessions.length} kelas (${summaryStr}) untuk tanggal ${formatShortDateId(multiAttDate)}${sourceLabel ? ` dari ${sourceLabel}` : ''}.${skippedForbidden > 0 ? ` (${skippedForbidden} baris di luar wewenang dilewati.)` : ''} Simpan sekarang?`,
      confirmLabel: 'Ya, Simpan Semua Kelas',
      onConfirm: () => {
        const res = onImportAttendanceBatch(sessions);
        setMultiAttImportOpen(false);
        setMultiAttPasteText('');
        if (sessions[0]?.className) {
          setLedgerClass(sessions[0].className);
          setLedgerSubject(multiAttSubject);
          setActiveSubMenu('ledger');
        }
        onToast(
          'success',
          `${res.totalStudentStatuses} status kehadiran di ${sessions.length} kelas berhasil disimpan.`
        );
      },
      onCancel: () => {
        onToast('info', 'Impor kehadiran banyak kelas dibatalkan.');
      },
    });
  };

  const handleMultiAttImportFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const buffer = await file.arrayBuffer();
      const wb = XLSX.read(buffer, { type: 'array' });
      const sheets = wb.SheetNames.map((name) => ({
        sheetName: name,
        rows: XLSX.utils.sheet_to_json<unknown[]>(wb.Sheets[name], {
          header: 1,
          defval: '',
        }),
      }));
      applyMultiClassAttendanceSheets(sheets, `"${file.name}"`);
    } catch {
      onToast('error', 'Gagal membaca file Excel/CSV.');
    } finally {
      if (multiAttFileInputRef.current) multiAttFileInputRef.current.value = '';
    }
  };

  // --- Move / Copy Class Attendance Helpers ---
  const moveSourceClassOptions = useMemo(() => {
    const map = new Map<string, number>();
    activeJournals.forEach((j) => {
      if (!caps.isAdmin && !roleScope.canWriteJournalFor(j.className, j.subject)) return;
      map.set(j.className, (map.get(j.className) || 0) + 1);
    });
    return Array.from(map.entries())
      .sort(([a], [b]) => compareClassNames(a, b))
      .map(([name, count]) => ({ name, count }));
  }, [activeJournals, caps.isAdmin, roleScope]);

  const moveSourceJournals = useMemo(
    () =>
      activeJournals.filter(
        (j) =>
          areClassNamesEquivalent(j.className, moveSourceClass) &&
          (caps.isAdmin || roleScope.canWriteJournalFor(j.className, j.subject)) &&
          (moveSubjectFilter === 'ALL' || j.subject === moveSubjectFilter)
      ),
    [activeJournals, moveSourceClass, moveSubjectFilter, caps.isAdmin, roleScope]
  );

  const moveSubjectOptions = useMemo(() => {
    const set = new Set<string>();
    activeJournals
      .filter(
        (j) =>
          areClassNamesEquivalent(j.className, moveSourceClass) &&
          (caps.isAdmin || roleScope.canWriteJournalFor(j.className, j.subject))
      )
      .forEach((j) => {
        if (j.subject) set.add(j.subject);
      });
    return Array.from(set).sort((a, b) => a.localeCompare(b, 'id'));
  }, [activeJournals, moveSourceClass, caps.isAdmin, roleScope]);

  const moveEffectiveTargetJournals = useMemo(() => {
    if (moveScopeMode === 'all') return moveSourceJournals;
    const idSet = new Set(moveSelectedJournalIds);
    return moveSourceJournals.filter((j) => idSet.has(j.id));
  }, [moveScopeMode, moveSourceJournals, moveSelectedJournalIds]);

  const moveTargetClassOptions = useMemo(() => {
    if (!moveSourceClass) return classOptions;
    return classOptions.filter((cls) => cls !== moveSourceClass);
  }, [classOptions, moveSourceClass]);

  const movePreviewStats = useMemo(() => {
    if (!moveSourceClass || !moveTargetClass) {
      return { total: 0, conflicts: 0, forbidden: 0, ready: 0 };
    }
    let conflicts = 0;
    let forbidden = 0;
    moveEffectiveTargetJournals.forEach((j) => {
      if (!caps.isAdmin && !roleScope.canWriteJournalFor(moveTargetClass, j.subject)) {
        forbidden += 1;
        return;
      }
      const hasConflict = activeJournals.some(
        (other) =>
          other.id !== j.id &&
          areClassNamesEquivalent(other.className, moveTargetClass) &&
          other.date === j.date &&
          other.subject.trim().toLowerCase() === j.subject.trim().toLowerCase() &&
          (other.jamKe || '').trim().toLowerCase() === (j.jamKe || '').trim().toLowerCase()
      );
      if (hasConflict) conflicts += 1;
    });
    const allowed = moveEffectiveTargetJournals.length - forbidden;
    const ready = moveOverwriteExisting ? allowed : Math.max(0, allowed - conflicts);
    return {
      total: moveEffectiveTargetJournals.length,
      conflicts,
      forbidden,
      ready,
    };
  }, [
    moveSourceClass,
    moveTargetClass,
    moveEffectiveTargetJournals,
    moveOverwriteExisting,
    activeJournals,
    caps.isAdmin,
    roleScope,
  ]);

  const openMoveClassModal = (preselectedJournalIds?: string[]) => {
    const preferredSrc =
      (activeSubMenu === 'ledger' && ledgerClass) ||
      (activeSubMenu === 'history' && historyClassFilter && historyClassFilter !== 'ALL'
        ? historyClassFilter
        : '') ||
      (activeSubMenu === 'planned' && plannedClassFilter && plannedClassFilter !== 'ALL'
        ? plannedClassFilter
        : '') ||
      moveSourceClassOptions[0]?.name ||
      '';
    const validSrc =
      moveSourceClassOptions.find((o) => areClassNamesEquivalent(o.name, preferredSrc))?.name ||
      moveSourceClassOptions[0]?.name ||
      '';
    const validTarget = classOptions.find((c) => c !== validSrc) || '';

    setMoveSourceClass(validSrc);
    setMoveTargetClass(validTarget);
    setMoveSubjectFilter('ALL');
    if (preselectedJournalIds && preselectedJournalIds.length > 0) {
      setMoveScopeMode('selected');
      setMoveSelectedJournalIds(preselectedJournalIds);
    } else {
      setMoveScopeMode('all');
      setMoveSelectedJournalIds(
        activeJournals
          .filter((j) => areClassNamesEquivalent(j.className, validSrc))
          .map((j) => j.id)
      );
    }
    setMoveAttendanceMapping('preserve_by_order');
    setMoveOverwriteExisting(false);
    setMoveDeleteSource(true);
    setMoveClassOpen(true);
  };

  const handleExecuteMoveClass = () => {
    if (!moveSourceClass || !moveTargetClass) {
      onToast('error', 'Pilih Kelas Asal dan Kelas Tujuan terlebih dahulu.');
      return;
    }
    if (moveSourceClass === moveTargetClass) {
      onToast('error', 'Kelas asal dan kelas tujuan tidak boleh sama.');
      return;
    }
    if (moveEffectiveTargetJournals.length === 0) {
      onToast('error', 'Tidak ada pertemuan kehadiran yang dipilih.');
      return;
    }
    if (movePreviewStats.ready === 0) {
      onToast(
        'error',
        movePreviewStats.forbidden === movePreviewStats.total
          ? `Anda tidak memiliki izin menulis jurnal/kehadiran di kelas ${moveTargetClass}.`
          : 'Semua pertemuan bentrok dengan data di kelas tujuan. Centang opsi "Timpa" jika ingin menggantinya.'
      );
      return;
    }

    const actionVerb = moveDeleteSource ? 'Memindahkan' : 'Menyalin';
    onConfirm({
      title: `${moveDeleteSource ? 'Pindahkan' : 'Salin'} Kehadiran ke Kelas ${moveTargetClass}?`,
      description: `${actionVerb} ${movePreviewStats.ready} pertemuan kehadiran dari kelas "${moveSourceClass}" ke "${moveTargetClass}"${
        movePreviewStats.conflicts > 0 && !moveOverwriteExisting
          ? ` (${movePreviewStats.conflicts} bentrok dilewati)`
          : ''
      }${moveDeleteSource ? '. Data pertemuan di kelas asal akan dihapus setelah dipindahkan.' : '. Data di kelas asal tetap dipertahankan.'}`,
      confirmLabel: moveDeleteSource ? 'Ya, Pindahkan' : 'Ya, Salin',
      onConfirm: () => {
        const result = onMoveJournalsClass({
          sourceClass: moveSourceClass,
          targetClass: moveTargetClass,
          journalIds: moveScopeMode === 'selected' ? moveSelectedJournalIds : undefined,
          subject: moveSubjectFilter === 'ALL' ? undefined : moveSubjectFilter,
          attendanceMapping: moveAttendanceMapping,
          overwriteExisting: moveOverwriteExisting,
          deleteSource: moveDeleteSource,
        });
        setMoveClassOpen(false);
        if (result.movedCount > 0) {
          setLedgerClass(moveTargetClass);
          if (historyClassFilter === moveSourceClass) setHistoryClassFilter(moveTargetClass);
          if (plannedClassFilter === moveSourceClass) setPlannedClassFilter(moveTargetClass);
          onToast(
            'success',
            `${result.movedCount} pertemuan kehadiran berhasil ${
              moveDeleteSource ? 'dipindahkan' : 'disalin'
            } dari ${moveSourceClass} ke ${moveTargetClass}${
              result.skippedConflict > 0 ? ` (${result.skippedConflict} bentrok dilewati)` : ''
            }.`
          );
        } else {
          onToast('error', 'Tidak ada data kehadiran yang dipindahkan.');
        }
      },
    });
  };

  return (
    <div className="space-y-6">
      {roleScope.emptyScopeNotice && (
        <div className="rounded-xl border border-amber-200 bg-amber-50 px-4 py-3 text-xs sm:text-sm text-amber-900">
          <strong>Informasi Lingkup ({caps.role}):</strong> {roleScope.emptyScopeNotice}
        </div>
      )}

      {/* Horizontal Sub-Menu Bar */}
      <nav
        aria-label="Sub-menu Jurnal Mengajar dan Presensi"
        className="bg-white border border-slate-200 rounded-xl p-1.5 flex flex-col sm:flex-row sm:flex-wrap sm:items-center gap-2"
      >
        {caps.canWriteJournals && (
          <div className="flex items-center gap-2 shrink-0 w-full sm:w-auto">
            <button
              type="button"
              onClick={() => {
                resetForm(activeSubMenu === 'planned' ? 'Direncanakan' : 'Terlaksana');
                setFormModalOpen(true);
              }}
              className="app-pressable w-full sm:w-auto px-3.5 py-2 min-h-[44px] sm:min-h-0 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white text-xs sm:text-sm font-semibold transition-colors inline-flex items-center justify-center gap-1.5 whitespace-nowrap shrink-0 shadow-xs"
            >
              <Plus className="w-4 h-4 shrink-0" />
              <span>{caps.isGuruBk ? 'Catat Layanan & Presensi BK' : 'Form Jurnal & Presensi Pertemuan'}</span>
            </button>
            <span className="hidden sm:block w-px h-6 bg-slate-200 shrink-0" aria-hidden="true" />
          </div>
        )}

        <div className="flex items-center gap-1.5 overflow-x-auto no-scrollbar pb-0.5 sm:pb-0">
          <button
            type="button"
            onClick={() => {
              if (activeSubMenu === 'history') return;
              confirmDiscardLedgerIfDirty(() => setActiveSubMenu('history'));
            }}
            className={`app-pressable px-3.5 py-2 min-h-[44px] sm:min-h-0 rounded-lg text-xs sm:text-sm font-semibold transition-colors inline-flex items-center gap-2 whitespace-nowrap shrink-0 ${
              activeSubMenu === 'history'
                ? 'bg-indigo-600 text-white shadow-xs'
                : 'text-slate-700 hover:bg-slate-100'
            }`}
          >
            <BookOpen className="w-4 h-4 shrink-0" />
            <span>Riwayat Jurnal Tersimpan</span>
            <span
              className={`px-1.5 py-0.5 rounded text-[11px] font-bold tabular-nums ${
                activeSubMenu === 'history'
                  ? 'bg-white/20 text-white'
                  : 'bg-indigo-50 text-indigo-700'
              }`}
            >
              {completedJournals.length}
            </span>
          </button>

          <button
            type="button"
            onClick={() => {
              if (activeSubMenu === 'planned') return;
              confirmDiscardLedgerIfDirty(() => setActiveSubMenu('planned'));
            }}
            className={`app-pressable px-3.5 py-2 min-h-[44px] sm:min-h-0 rounded-lg text-xs sm:text-sm font-semibold transition-colors inline-flex items-center gap-2 whitespace-nowrap shrink-0 ${
              activeSubMenu === 'planned'
                ? 'bg-indigo-600 text-white shadow-xs'
                : 'text-slate-700 hover:bg-slate-100'
            }`}
          >
            <CalendarClock className="w-4 h-4 shrink-0" />
            <span>Rencana &amp; Upload Jurnal</span>
            <span
              className={`px-1.5 py-0.5 rounded text-[11px] font-bold tabular-nums ${
                activeSubMenu === 'planned'
                  ? 'bg-white/20 text-white'
                  : plannedJournals.length > 0
                  ? 'bg-amber-100 text-amber-800'
                  : 'bg-slate-100 text-slate-600'
              }`}
            >
              {plannedJournals.length}
            </span>
          </button>

          <button
            type="button"
            onClick={() => {
              if (activeSubMenu === 'ledger') return;
              setActiveSubMenu('ledger');
            }}
            className={`app-pressable px-3.5 py-2 min-h-[44px] sm:min-h-0 rounded-lg text-xs sm:text-sm font-semibold transition-colors inline-flex items-center gap-2 whitespace-nowrap shrink-0 ${
              activeSubMenu === 'ledger'
                ? 'bg-indigo-600 text-white shadow-xs'
                : 'text-slate-700 hover:bg-slate-100'
            }`}
          >
            <Grid3x3 className="w-4 h-4 shrink-0" />
            <span>Leger Kehadiran per Kelas</span>
          </button>
        </div>

        {caps.canWriteJournals && classOptions.length > 0 && (
          <div className="flex items-center gap-1.5 shrink-0 w-full sm:w-auto sm:ml-auto">
            <button
              type="button"
              onClick={() => openMoveClassModal()}
              className="app-pressable flex-1 sm:flex-none px-3 py-2 min-h-[44px] sm:min-h-0 rounded-lg border border-amber-200 bg-amber-50 hover:bg-amber-100 text-amber-800 text-xs sm:text-sm font-semibold transition-colors inline-flex items-center justify-center gap-1.5 whitespace-nowrap shrink-0"
              title="Pindahkan atau salin data kehadiran yang salah input ke kelas lain"
            >
              <ArrowRightLeft className="w-4 h-4 shrink-0" />
              <span>Pindah / Salin Kelas</span>
            </button>
            <button
              type="button"
              onClick={openMultiAttImportModal}
              className="app-pressable flex-1 sm:flex-none px-3 py-2 min-h-[44px] sm:min-h-0 rounded-lg border border-indigo-200 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 text-xs sm:text-sm font-semibold transition-colors inline-flex items-center justify-center gap-1.5 whitespace-nowrap shrink-0"
              title="Unduh template & impor kehadiran banyak kelas sekaligus"
            >
              <Layers className="w-4 h-4 shrink-0" />
              <span>Impor Banyak Kelas</span>
            </button>
          </div>
        )}

        {!caps.canWriteJournals && (
          <div className="flex items-center gap-2 shrink-0 w-full sm:w-auto sm:ml-auto">
            <span className="px-3 py-1.5 rounded-lg bg-amber-50 border border-amber-200 text-amber-800 text-xs font-semibold whitespace-nowrap shrink-0">
              Mode Supervisi (Baca-Saja)
            </span>
          </div>
        )}
      </nav>

      {/* BAGIAN 1: RIWAYAT JURNAL TERSIMPAN */}
      {activeSubMenu === 'history' && (
      <section className="bg-white border border-slate-200 rounded-xl overflow-hidden">
        <div className="px-4 sm:px-5 py-4 space-y-3 border-b border-slate-200">
          <div className="flex flex-col lg:flex-row lg:items-end lg:justify-between gap-3">
            <div className="min-w-0">
              <div className="flex flex-wrap items-center gap-2">
                <h2 className="text-base font-bold text-slate-900">
                  Riwayat Jurnal Tersimpan
                </h2>
                <span className="text-xs text-slate-500 tabular-nums">
                  ·{' '}
                  {(historyClassFilter && historyClassFilter !== 'ALL') || historySearch.trim()
                    ? `${filteredHistory.length} dari ${completedJournals.length}`
                    : filteredHistory.length}{' '}
                  jurnal terlaksana · TA {session.academicYear} ({session.semester})
                </span>
              </div>
              <p className="text-xs text-slate-500 mt-0.5">
                Cari, filter per kelas, pilih untuk edit, duplikat, hapus, impor, ekspor, atau cetak
              </p>
            </div>

            <div className="grid grid-cols-1 min-[430px]:grid-cols-2 sm:flex sm:flex-wrap items-end gap-2.5 w-full lg:w-auto">
              <div className="w-full sm:w-auto">
                <label htmlFor="jrn-hist-class" className="block text-[11px] font-semibold text-slate-600 mb-1">
                  Kelas
                </label>
                <select
                  id="jrn-hist-class"
                  value={historyClassFilter}
                  onChange={(e) => setHistoryClassFilter(e.target.value)}
                  aria-label="Filter riwayat berdasarkan kelas"
                  className="w-full sm:w-auto px-3 py-2 text-xs sm:text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                >
                  <option value="">--Pilih Kelas--</option>
                  <option value="ALL">Semua Kelas</option>
                  {classOptions.map((c) => {
                    const special = isSpecialClass(c, settings.specialClassMemberships);
                    return (
                      <option key={c} value={c}>
                        {special ? `${c} (Khusus)` : c}
                      </option>
                    );
                  })}
                </select>
              </div>

              <div className="w-full sm:w-auto">
                <label htmlFor="jrn-hist-search" className="block text-[11px] font-semibold text-slate-600 mb-1">
                  Cari Jurnal
                </label>
                <div className="relative">
                  <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
                  <input
                    id="jrn-hist-search"
                    type="text"
                    value={historySearch}
                    onChange={(e) => setHistorySearch(e.target.value)}
                    placeholder="Cari materi / mapel..."
                    className="pl-9 pr-3 py-2 text-xs sm:text-sm border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600 w-full sm:w-56"
                  />
                </div>
              </div>

              {caps.canWriteJournals && (
                <button
                  type="button"
                  onClick={() => {
                    setImportDefaultStatus('Terlaksana');
                    setShowImportBox((prev) => !prev);
                  }}
                  className="app-pressable min-[430px]:col-span-2 sm:col-span-1 w-full sm:w-auto min-h-[44px] sm:min-h-0 px-3 py-2 rounded-lg border border-indigo-200 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 text-xs font-semibold inline-flex items-center justify-center gap-1.5 whitespace-nowrap"
                >
                  <Upload className="w-3.5 h-3.5" />
                  {showImportBox ? 'Tutup Impor' : 'Impor / Upload'}
                </button>
              )}
            </div>
          </div>

          {caps.canWriteJournals && shiftedRepairCandidates.length > 0 && (
            <div className="p-3.5 rounded-xl bg-amber-50 border border-amber-200 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2.5">
              <div className="text-xs text-amber-900 space-y-0.5">
                <p className="font-bold">
                  Terdeteksi {shiftedRepairCandidates.length} jurnal dengan posisi kolom bergeser
                </p>
                <p className="text-amber-800">
                  Tanggal terbaca di kolom Jam, Jam di kolom Kelas, dan Kelas di kolom Mata Pelajaran akibat impor dengan kolom No.
                </p>
              </div>
              <button
                type="button"
                onClick={handleRepairShiftedJournals}
                className="app-pressable px-3.5 py-2 rounded-lg bg-amber-600 hover:bg-amber-700 text-white text-xs font-semibold whitespace-nowrap shrink-0 shadow-xs"
              >
                Perbaiki Posisi Kolom ({shiftedRepairCandidates.length})
              </button>
            </div>
          )}

          {caps.canWriteJournals && showImportBox && (
            <div className="p-4 rounded-xl bg-slate-50 border border-slate-200 space-y-3">
              <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2">
                <p className="text-xs text-slate-600">
                  Format kolom: <strong>Tanggal (YYYY-MM-DD), Jam Ke, Kelas, Mata Pelajaran, Materi Pokok, Kegiatan Pembelajaran</strong>, serta kolom opsional <strong>Status</strong> (<span className="font-mono-tabular">Direncanakan</span> / <span className="font-mono-tabular">Terlaksana</span>). File dengan kolom <strong>No</strong> di awal atau hasil ekspor Excel akan otomatis disesuaikan.
                </p>
              </div>
              <div className="flex flex-wrap items-center gap-2">
                <span className="text-xs font-semibold text-slate-700">Simpan default hasil unggah sebagai:</span>
                <div className="inline-flex rounded-lg border border-slate-200 bg-white p-0.5">
                  <button
                    type="button"
                    onClick={() => setImportDefaultStatus('Direncanakan')}
                    className={`px-3 py-1.5 rounded-md text-xs font-semibold transition-colors whitespace-nowrap ${
                      importDefaultStatus === 'Direncanakan'
                        ? 'bg-amber-500 text-white shadow-xs'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    Direncanakan (Rencana / Draft)
                  </button>
                  <button
                    type="button"
                    onClick={() => setImportDefaultStatus('Terlaksana')}
                    className={`px-3 py-1.5 rounded-md text-xs font-semibold transition-colors whitespace-nowrap ${
                      importDefaultStatus === 'Terlaksana'
                        ? 'bg-indigo-600 text-white shadow-xs'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    Terlaksana (Langsung Selesai)
                  </button>
                </div>
              </div>
              <textarea
                rows={3}
                value={pasteText}
                onChange={(e) => setPasteText(e.target.value)}
                placeholder="Tempel baris jurnal atau rencana pembelajaran dari Excel/CSV di sini..."
                className="w-full px-3 py-2 text-xs font-mono-tabular border border-slate-200 bg-white rounded-lg focus:outline-none focus:border-indigo-600"
              />
              <div className="flex flex-wrap items-center justify-between gap-2">
                <div>
                  <input
                    ref={fileInputRef}
                    type="file"
                    accept=".xlsx,.xls,.csv"
                    onChange={handleImportJournalFile}
                    className="hidden"
                    id="journal-file-upload"
                  />
                  <label
                    htmlFor="journal-file-upload"
                    className="cursor-pointer px-3 py-1.5 rounded-lg border border-slate-200 bg-white hover:bg-slate-100 text-xs font-semibold text-slate-700 inline-flex items-center gap-1.5"
                  >
                    <Upload className="w-3.5 h-3.5 text-indigo-600" />
                    Unggah File Excel / CSV
                  </label>
                </div>
                <button
                  type="button"
                  onClick={handleImportPasteJournals}
                  className="px-3.5 py-1.5 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white text-xs font-semibold inline-flex items-center gap-1.5"
                >
                  <Plus className="w-3.5 h-3.5" />
                  Proses Impor Teks
                </button>
              </div>
            </div>
          )}

          <div className="flex flex-wrap items-center justify-between gap-2 pt-2 border-t border-slate-100">
            <span className="text-xs text-slate-500">
              {selectedIds.size > 0
                ? `${selectedIds.size} jurnal dipilih`
                : `Menampilkan ${filteredHistory.length} jurnal`}
            </span>
            <TableExportToolbar
              selectedCount={caps.canWriteJournals ? deletableSelectedIds.length : 0}
              onDeleteSelected={
                caps.canWriteJournals && deletableSelectedIds.length > 0
                  ? handleBulkDelete
                  : undefined
              }
              onDownloadTemplate={caps.canWriteJournals ? handleDownloadJournalTemplate : undefined}
              onExportXlsx={() => {
                const { headers, rows } = buildHistoryDataset();
                exportRowsToXlsx('Riwayat Jurnal', headers, rows, `Riwayat_Jurnal_${getTodayISO()}.xlsx`);
                onToast('success', 'Riwayat jurnal diekspor ke XLSX.');
              }}
              onExportXls={() => {
                const { headers, rows } = buildHistoryDataset();
                exportRowsToXls('Riwayat Jurnal', headers, rows, `Riwayat_Jurnal_${getTodayISO()}.xls`);
                onToast('success', 'Riwayat jurnal diekspor ke XLS.');
              }}
              onExportWord={(cfg) => {
                const { headers, rows } = buildHistoryDataset();
                exportDatasetToWordDoc({
                  db,
                  title: 'JURNAL KEGIATAN MENGAJAR GURU',
                  subtitle: `TA ${session.academicYear} · Semester ${session.semester}`,
                  headers,
                  rows,
                  filename: `Riwayat_Jurnal_${getTodayISO()}.doc`,
                  orientation: cfg.orientation,
                  paperSize: cfg.paperSize,
                });
                onToast('success', 'Dokumen Word (.doc) Riwayat Jurnal diunduh.');
              }}
              onExportPdf={(cfg) => {
                const { headers, rows } = buildHistoryDataset();
                exportDatasetToPdf({
                  db,
                  title: 'JURNAL KEGIATAN MENGAJAR GURU',
                  subtitle: `TA ${session.academicYear} · Semester ${session.semester}`,
                  headers,
                  rows,
                  filename: `Riwayat_Jurnal_${getTodayISO()}.pdf`,
                  orientation: cfg.orientation,
                  paperSize: cfg.paperSize,
                });
                onToast('success', 'Dokumen PDF Riwayat Jurnal diunduh.');
              }}
              onPrint={(cfg) => {
                const { headers, rows } = buildHistoryDataset();
                printDatasetExact({
                  db,
                  title: 'JURNAL KEGIATAN MENGAJAR GURU',
                  subtitle: `TA ${session.academicYear} · Semester ${session.semester}`,
                  headers,
                  rows,
                  orientation: cfg.orientation,
                  paperSize: cfg.paperSize,
                });
                onToast('info', 'Menyiapkan tampilan cetak riwayat jurnal...');
              }}
            />
          </div>
        </div>

        {/* Mobile Card View Riwayat Jurnal (< 768px) */}
        <div className="md:hidden">
          {filteredHistory.length === 0 ? (
            <div className="px-4 py-10 text-center text-sm text-slate-500 space-y-2.5">
              {completedJournals.length === 0 ? (
                <p>
                  {historyEmptyDiagnostic.selectedCls && historyEmptyDiagnostic.plannedForClass > 0
                    ? `Belum ada jurnal terlaksana untuk kelas ${historyEmptyDiagnostic.selectedCls} pada TA ${session.academicYear} · Semester ${session.semester}, namun tersedia ${historyEmptyDiagnostic.plannedForClass} rencana jurnal.`
                    : historyEmptyDiagnostic.selectedCls && historyEmptyDiagnostic.otherPeriodCount > 0
                    ? `Belum ada jurnal terlaksana untuk kelas ${historyEmptyDiagnostic.selectedCls} pada TA ${session.academicYear} · Semester ${session.semester}. Ditemukan ${historyEmptyDiagnostic.otherPeriodCount} jurnal pada periode ${historyEmptyDiagnostic.otherPeriodLabels.join(', ')}.`
                    : `Belum ada jurnal terlaksana pada TA ${session.academicYear} · Semester ${session.semester} sesuai lingkup Anda.`}
                </p>
              ) : historyEmptyDiagnostic.selectedCls && !historySearch.trim() ? (
                <>
                  <p>
                    Belum ada jurnal terlaksana untuk kelas{' '}
                    <strong className="text-slate-700">{historyEmptyDiagnostic.selectedCls}</strong>{' '}
                    pada TA {session.academicYear} · Semester {session.semester}.
                  </p>
                  {historyEmptyDiagnostic.otherPeriodCount > 0 && (
                    <p className="text-xs text-amber-700">
                      Ditemukan {historyEmptyDiagnostic.otherPeriodCount} jurnal kelas{' '}
                      {historyEmptyDiagnostic.selectedCls} pada periode{' '}
                      {historyEmptyDiagnostic.otherPeriodLabels.join(', ')}.
                    </p>
                  )}
                  {historyEmptyDiagnostic.availableCompletedClasses.length > 0 && (
                    <p className="text-xs text-slate-400">
                      Kelas dengan riwayat tersimpan:{' '}
                      {historyEmptyDiagnostic.availableCompletedClasses.slice(0, 6).join(', ')}
                      {historyEmptyDiagnostic.availableCompletedClasses.length > 6 ? ', ...' : ''}
                    </p>
                  )}
                </>
              ) : (
                <p>Tidak ada riwayat jurnal yang cocok dengan filter saat ini.</p>
              )}
              <div className="flex flex-wrap items-center justify-center gap-2 pt-1">
                {historyEmptyDiagnostic.selectedCls && historyEmptyDiagnostic.plannedForClass > 0 && (
                  <button
                    type="button"
                    onClick={() => {
                      setPlannedClassFilter(historyEmptyDiagnostic.selectedCls);
                      setActiveSubMenu('planned');
                    }}
                    className="px-3 py-1.5 rounded-lg bg-amber-50 border border-amber-200 text-amber-800 text-xs font-semibold hover:bg-amber-100"
                  >
                    Lihat {historyEmptyDiagnostic.plannedForClass} Rencana Kelas{' '}
                    {historyEmptyDiagnostic.selectedCls}
                  </button>
                )}
                {completedJournals.length > 0 && (
                  <button
                    type="button"
                    onClick={() => {
                      setHistoryClassFilter('ALL');
                      setHistorySearch('');
                    }}
                    className="px-3 py-1.5 rounded-lg bg-indigo-50 border border-indigo-200 text-indigo-700 text-xs font-semibold hover:bg-indigo-100"
                  >
                    Tampilkan Semua Kelas ({completedJournals.length})
                  </button>
                )}
              </div>
            </div>
          ) : (
            <div className="divide-y divide-slate-100">
              <div className="px-4 py-2.5 bg-slate-50 flex items-center justify-between gap-2">
                <label className="inline-flex items-center gap-2 text-xs font-semibold text-slate-700 cursor-pointer min-h-[36px]">
                  <input
                    type="checkbox"
                    checked={
                      filteredHistory.length > 0 &&
                      filteredHistory.every((j) => selectedIds.has(j.id))
                    }
                    onChange={toggleSelectAll}
                    aria-label="Pilih semua jurnal"
                    className="rounded border-slate-300 text-indigo-600 focus:ring-indigo-600 w-4 h-4"
                  />
                  <span>Pilih semua ({filteredHistory.length})</span>
                </label>
              </div>
              {filteredHistory.map((j) => {
                const sum = summarizeJournalRow(j);
                const checked = selectedIds.has(j.id);
                const canEditRow = caps.canWriteJournals && roleScope.canWriteJournalFor(j.className, j.subject);
                return (
                  <div
                    key={j.id}
                    className={`p-4 space-y-2.5 transition-colors ${checked ? 'bg-indigo-50/40' : ''}`}
                  >
                    <div className="flex items-start justify-between gap-2.5">
                      <div className="flex items-start gap-2.5 min-w-0">
                        <input
                          type="checkbox"
                          checked={checked}
                          onChange={() => toggleSelectRow(j.id)}
                          aria-label={`Pilih jurnal ${j.topic}`}
                          className="mt-1 rounded border-slate-300 text-indigo-600 focus:ring-indigo-600 w-4 h-4 shrink-0"
                        />
                        <div className="min-w-0">
                          <div className="flex flex-wrap items-center gap-1.5 text-[11px]">
                            <span className="font-bold text-slate-900 tabular-nums">
                              {formatShortDateId(j.date)}
                            </span>
                            <span className="px-1.5 py-0.5 rounded bg-slate-100 text-slate-600 font-semibold tabular-nums">
                              Jam {j.jamKe}
                            </span>
                            <span className="px-2 py-0.5 rounded bg-indigo-50 text-indigo-700 font-bold">
                              {j.className}
                            </span>
                          </div>
                          <p className="mt-1 text-xs font-semibold text-indigo-700">{j.subject}</p>
                          <p className="text-sm font-bold text-slate-900 mt-0.5">{j.topic}</p>
                          {j.activity && (
                            <p className="text-xs text-slate-500 mt-0.5 line-clamp-2">{j.activity}</p>
                          )}
                        </div>
                      </div>
                    </div>

                    <div className="flex flex-wrap items-center gap-1.5 text-[11px] tabular-nums pl-6">
                      <span className="px-2 py-0.5 rounded bg-emerald-50 text-emerald-700 font-semibold">H: {sum.counts.H}</span>
                      <span className="px-2 py-0.5 rounded bg-amber-50 text-amber-700 font-semibold">S: {sum.counts.S}</span>
                      <span className="px-2 py-0.5 rounded bg-sky-50 text-sky-700 font-semibold">I: {sum.counts.I}</span>
                      <span className="px-2 py-0.5 rounded bg-rose-50 text-rose-700 font-semibold">A: {sum.counts.A}</span>
                      <span className="px-2 py-0.5 rounded bg-violet-50 text-violet-700 font-semibold">D: {sum.counts.D}</span>
                    </div>

                    {caps.canWriteJournals && canEditRow && (
                      <div className="flex flex-wrap items-center gap-2 pt-1">
                        <button
                          type="button"
                          onClick={() => handleStartEdit(j)}
                          className="app-pressable flex-1 min-w-[85px] min-h-[44px] px-3 py-2 rounded-lg border border-slate-200 text-xs font-semibold text-slate-700 hover:bg-slate-100 inline-flex items-center justify-center gap-1.5"
                        >
                          <Pencil className="w-3.5 h-3.5" />
                          <span>Edit</span>
                        </button>
                        <button
                          type="button"
                          onClick={() => handleStartDuplicate(j)}
                          className="app-pressable flex-1 min-w-[95px] min-h-[44px] px-3 py-2 rounded-lg border border-indigo-200 text-xs font-semibold text-indigo-700 bg-indigo-50/60 hover:bg-indigo-100 inline-flex items-center justify-center gap-1.5"
                        >
                          <Copy className="w-3.5 h-3.5" />
                          <span>Duplikat</span>
                        </button>
                        <button
                          type="button"
                          onClick={() => handleSingleDelete(j)}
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

        {/* Desktop & Tablet Table View (>= 768px) */}
        <div className="hidden md:block overflow-x-auto max-h-[420px] table-scroll">
          <table className="w-full text-left border-collapse text-sm">
            <thead className="sticky top-0 z-10 bg-slate-100 text-slate-700 text-xs font-semibold border-b border-slate-200">
              <tr>
                <th className="px-4 py-3 w-10">
                  <input
                    type="checkbox"
                    checked={
                      filteredHistory.length > 0 &&
                      filteredHistory.every((j) => selectedIds.has(j.id))
                    }
                    onChange={toggleSelectAll}
                    aria-label="Pilih semua jurnal"
                    className="rounded border-slate-300 text-indigo-600 focus:ring-indigo-600"
                  />
                </th>
                <th className="px-4 py-3 whitespace-nowrap">Tanggal</th>
                <th className="px-4 py-3 whitespace-nowrap">Jam</th>
                <th className="px-4 py-3 whitespace-nowrap">Kelas</th>
                <th className="px-4 py-3 whitespace-nowrap">Mata Pelajaran</th>
                <th className="px-4 py-3 min-w-[240px]">Materi Pokok & Kegiatan</th>
                <th className="px-4 py-3 whitespace-nowrap text-right">Rekap Absen</th>
                {caps.canWriteJournals && (
                  <th className="px-4 py-3 whitespace-nowrap text-right">Aksi</th>
                )}
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 text-slate-700">
              {filteredHistory.length === 0 ? (
                <tr>
                  <td colSpan={caps.canWriteJournals ? 8 : 7} className="px-4 py-10 text-center text-sm text-slate-500">
                    <div className="space-y-2.5 max-w-xl mx-auto">
                      {completedJournals.length === 0 ? (
                        <p>
                          {historyEmptyDiagnostic.selectedCls && historyEmptyDiagnostic.plannedForClass > 0
                            ? `Belum ada jurnal terlaksana untuk kelas ${historyEmptyDiagnostic.selectedCls} pada TA ${session.academicYear} · Semester ${session.semester}, namun tersedia ${historyEmptyDiagnostic.plannedForClass} rencana jurnal.`
                            : historyEmptyDiagnostic.selectedCls && historyEmptyDiagnostic.otherPeriodCount > 0
                            ? `Belum ada jurnal terlaksana untuk kelas ${historyEmptyDiagnostic.selectedCls} pada TA ${session.academicYear} · Semester ${session.semester}. Ditemukan ${historyEmptyDiagnostic.otherPeriodCount} jurnal pada periode ${historyEmptyDiagnostic.otherPeriodLabels.join(', ')}.`
                            : `Belum ada jurnal terlaksana pada TA ${session.academicYear} · Semester ${session.semester} sesuai lingkup Anda.`}
                        </p>
                      ) : historyEmptyDiagnostic.selectedCls && !historySearch.trim() ? (
                        <>
                          <p>
                            Belum ada jurnal terlaksana untuk kelas{' '}
                            <strong className="text-slate-700">{historyEmptyDiagnostic.selectedCls}</strong>{' '}
                            pada TA {session.academicYear} · Semester {session.semester}.
                          </p>
                          {historyEmptyDiagnostic.otherPeriodCount > 0 && (
                            <p className="text-xs text-amber-700">
                              Ditemukan {historyEmptyDiagnostic.otherPeriodCount} jurnal kelas{' '}
                              {historyEmptyDiagnostic.selectedCls} pada periode{' '}
                              {historyEmptyDiagnostic.otherPeriodLabels.join(', ')}.
                            </p>
                          )}
                          {historyEmptyDiagnostic.availableCompletedClasses.length > 0 && (
                            <p className="text-xs text-slate-400">
                              Kelas dengan riwayat tersimpan:{' '}
                              {historyEmptyDiagnostic.availableCompletedClasses.slice(0, 8).join(', ')}
                              {historyEmptyDiagnostic.availableCompletedClasses.length > 8 ? ', ...' : ''}
                            </p>
                          )}
                        </>
                      ) : (
                        <p>Tidak ada riwayat jurnal yang cocok dengan filter saat ini.</p>
                      )}
                      <div className="flex flex-wrap items-center justify-center gap-2 pt-1">
                        {historyEmptyDiagnostic.selectedCls && historyEmptyDiagnostic.plannedForClass > 0 && (
                          <button
                            type="button"
                            onClick={() => {
                              setPlannedClassFilter(historyEmptyDiagnostic.selectedCls);
                              setActiveSubMenu('planned');
                            }}
                            className="px-3 py-1.5 rounded-lg bg-amber-50 border border-amber-200 text-amber-800 text-xs font-semibold hover:bg-amber-100"
                          >
                            Lihat {historyEmptyDiagnostic.plannedForClass} Rencana Kelas{' '}
                            {historyEmptyDiagnostic.selectedCls}
                          </button>
                        )}
                        {completedJournals.length > 0 && (
                          <button
                            type="button"
                            onClick={() => {
                              setHistoryClassFilter('ALL');
                              setHistorySearch('');
                            }}
                            className="px-3 py-1.5 rounded-lg bg-indigo-50 border border-indigo-200 text-indigo-700 text-xs font-semibold hover:bg-indigo-100"
                          >
                            Tampilkan Semua Kelas ({completedJournals.length})
                          </button>
                        )}
                      </div>
                    </div>
                  </td>
                </tr>
              ) : (
                filteredHistory.map((j) => {
                  const sum = summarizeJournalRow(j);
                  const checked = selectedIds.has(j.id);
                  const canEditRow = caps.canWriteJournals && roleScope.canWriteJournalFor(j.className, j.subject);
                  return (
                    <tr
                      key={j.id}
                      className={`hover:bg-slate-50/80 transition-colors ${
                        checked ? 'bg-indigo-50/40' : ''
                      }`}
                    >
                      <td className="px-4 py-3">
                        <input
                          type="checkbox"
                          checked={checked}
                          onChange={() => toggleSelectRow(j.id)}
                          aria-label={`Pilih jurnal ${j.topic}`}
                          className="rounded border-slate-300 text-indigo-600 focus:ring-indigo-600"
                        />
                      </td>
                      <td className="px-4 py-3 whitespace-nowrap tabular-nums font-medium text-slate-900">
                        {formatShortDateId(j.date)}
                      </td>
                      <td className="px-4 py-3 whitespace-nowrap tabular-nums text-slate-600">
                        {j.jamKe}
                      </td>
                      <td className="px-4 py-3 whitespace-nowrap font-semibold text-slate-900">
                        {j.className}
                      </td>
                      <td className="px-4 py-3 whitespace-nowrap">{j.subject}</td>
                      <td className="px-4 py-3">
                        <p className="font-medium text-slate-900">{j.topic}</p>
                        <p className="text-xs text-slate-500 mt-0.5 line-clamp-1">{j.activity}</p>
                      </td>
                      <td className="px-4 py-3 whitespace-nowrap text-right tabular-nums text-xs">
                        H:{sum.counts.H} · S:{sum.counts.S} · I:{sum.counts.I} · A:{sum.counts.A} · D:{sum.counts.D}
                      </td>
                      {caps.canWriteJournals && (
                        <td className="px-4 py-3 whitespace-nowrap text-right">
                          {canEditRow ? (
                            <div className="inline-flex items-center gap-1.5">
                              <button
                                type="button"
                                onClick={() => handleStartEdit(j)}
                                className="px-2.5 py-1.5 rounded-md border border-slate-200 text-xs font-medium text-slate-700 hover:bg-slate-100 inline-flex items-center gap-1"
                              >
                                <Pencil className="w-3.5 h-3.5" />
                                Edit
                              </button>
                              <button
                                type="button"
                                onClick={() => handleStartDuplicate(j)}
                                className="px-2.5 py-1.5 rounded-md border border-indigo-200 text-xs font-medium text-indigo-700 bg-indigo-50/60 hover:bg-indigo-100 inline-flex items-center gap-1"
                              >
                                <Copy className="w-3.5 h-3.5" />
                                Duplikat
                              </button>
                              <button
                                type="button"
                                onClick={() => handleSingleDelete(j)}
                                className="px-2.5 py-1.5 rounded-md border border-rose-200 text-xs font-medium text-rose-700 hover:bg-rose-50 inline-flex items-center gap-1"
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
      </section>
      )}

      {/* BAGIAN 2: RENCANA & UPLOAD JURNAL */}
      {activeSubMenu === 'planned' && (
      <section className="bg-white border border-slate-200 rounded-xl overflow-hidden">
        <div className="px-4 sm:px-5 py-4 space-y-3 border-b border-slate-200">
          <div className="flex flex-col lg:flex-row lg:items-end lg:justify-between gap-3">
            <div className="min-w-0">
              <div className="flex flex-wrap items-center gap-2">
                <h2 className="text-base font-bold text-slate-900">
                  Rencana &amp; Upload Jurnal Mengajar
                </h2>
                <span className="text-xs text-slate-500 tabular-nums">
                  · {filteredPlanned.length} rencana · TA {session.academicYear} ({session.semester})
                </span>
              </div>
              <p className="text-xs text-slate-500 mt-0.5">
                Rencanakan atau unggah file Excel/CSV lebih dulu; saat jam mengajar tiba, klik <strong>Cek &amp; Selesaikan</strong> untuk memeriksa materi, mengabsen, atau mengedit seperlunya.
              </p>
            </div>

            <div className="grid grid-cols-1 min-[430px]:grid-cols-2 sm:flex sm:flex-wrap items-end gap-2.5 w-full lg:w-auto">
              <div className="w-full sm:w-auto">
                <label htmlFor="jrn-plan-class" className="block text-[11px] font-semibold text-slate-600 mb-1">
                  Kelas
                </label>
                <select
                  id="jrn-plan-class"
                  value={plannedClassFilter}
                  onChange={(e) => setPlannedClassFilter(e.target.value)}
                  aria-label="Filter rencana jurnal berdasarkan kelas"
                  className="w-full sm:w-auto px-3 py-2 text-xs sm:text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                >
                  <option value="">--Pilih Kelas--</option>
                  <option value="ALL">Semua Kelas</option>
                  {classOptions.map((c) => {
                    const special = isSpecialClass(c, settings.specialClassMemberships);
                    return (
                      <option key={c} value={c}>
                        {special ? `${c} (Khusus)` : c}
                      </option>
                    );
                  })}
                </select>
              </div>

              <div className="w-full sm:w-auto">
                <label htmlFor="jrn-plan-search" className="block text-[11px] font-semibold text-slate-600 mb-1">
                  Cari Rencana
                </label>
                <div className="relative">
                  <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
                  <input
                    id="jrn-plan-search"
                    type="text"
                    value={plannedSearch}
                    onChange={(e) => setPlannedSearch(e.target.value)}
                    placeholder="Cari materi / mapel..."
                    className="pl-9 pr-3 py-2 text-xs sm:text-sm border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600 w-full sm:w-52"
                  />
                </div>
              </div>

              {caps.canWriteJournals && (
                <div className="min-[430px]:col-span-2 sm:col-span-1 flex flex-wrap items-center gap-2">
                  <button
                    type="button"
                    onClick={() => {
                      resetForm('Direncanakan');
                      setFormModalOpen(true);
                    }}
                    className="app-pressable flex-1 sm:flex-initial min-h-[44px] sm:min-h-0 px-3 py-2 rounded-lg bg-amber-500 hover:bg-amber-600 text-white text-xs font-semibold inline-flex items-center justify-center gap-1.5 whitespace-nowrap"
                  >
                    <Plus className="w-3.5 h-3.5" />
                    Buat Rencana
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      setImportDefaultStatus('Direncanakan');
                      setShowImportBox((prev) => !prev);
                    }}
                    className="app-pressable flex-1 sm:flex-initial min-h-[44px] sm:min-h-0 px-3 py-2 rounded-lg border border-indigo-200 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 text-xs font-semibold inline-flex items-center justify-center gap-1.5 whitespace-nowrap"
                  >
                    <Upload className="w-3.5 h-3.5" />
                    {showImportBox ? 'Tutup Upload' : 'Upload Rencana'}
                  </button>
                </div>
              )}
            </div>
          </div>

          {caps.canWriteJournals && shiftedRepairCandidates.length > 0 && (
            <div className="p-3.5 rounded-xl bg-amber-50 border border-amber-200 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2.5">
              <div className="text-xs text-amber-900 space-y-0.5">
                <p className="font-bold">
                  Terdeteksi {shiftedRepairCandidates.length} jurnal dengan posisi kolom bergeser
                </p>
                <p className="text-amber-800">
                  Tanggal terbaca di kolom Jam, Jam di kolom Kelas, dan Kelas di kolom Mata Pelajaran akibat impor dengan kolom No.
                </p>
              </div>
              <button
                type="button"
                onClick={handleRepairShiftedJournals}
                className="app-pressable px-3.5 py-2 rounded-lg bg-amber-600 hover:bg-amber-700 text-white text-xs font-semibold whitespace-nowrap shrink-0 shadow-xs"
              >
                Perbaiki Posisi Kolom ({shiftedRepairCandidates.length})
              </button>
            </div>
          )}

          {caps.canWriteJournals && showImportBox && (
            <div className="p-4 rounded-xl bg-slate-50 border border-slate-200 space-y-3">
              <p className="text-xs text-slate-600">
                Format kolom: <strong>Tanggal (YYYY-MM-DD), Jam Ke, Kelas, Mata Pelajaran, Materi Pokok, Kegiatan Pembelajaran</strong>, serta kolom opsional <strong>Status</strong> (<span className="font-mono-tabular">Direncanakan</span> / <span className="font-mono-tabular">Terlaksana</span>). File dengan kolom <strong>No</strong> di awal atau hasil ekspor Excel akan otomatis disesuaikan.
              </p>
              <div className="flex flex-wrap items-center gap-2">
                <span className="text-xs font-semibold text-slate-700">Simpan default hasil unggah sebagai:</span>
                <div className="inline-flex rounded-lg border border-slate-200 bg-white p-0.5">
                  <button
                    type="button"
                    onClick={() => setImportDefaultStatus('Direncanakan')}
                    className={`px-3 py-1.5 rounded-md text-xs font-semibold transition-colors whitespace-nowrap ${
                      importDefaultStatus === 'Direncanakan'
                        ? 'bg-amber-500 text-white shadow-xs'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    Direncanakan (Rencana / Draft)
                  </button>
                  <button
                    type="button"
                    onClick={() => setImportDefaultStatus('Terlaksana')}
                    className={`px-3 py-1.5 rounded-md text-xs font-semibold transition-colors whitespace-nowrap ${
                      importDefaultStatus === 'Terlaksana'
                        ? 'bg-indigo-600 text-white shadow-xs'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    Terlaksana (Langsung Selesai)
                  </button>
                </div>
              </div>
              <textarea
                rows={3}
                value={pasteText}
                onChange={(e) => setPasteText(e.target.value)}
                placeholder="Tempel baris rencana jurnal dari Excel/CSV di sini..."
                className="w-full px-3 py-2 text-xs font-mono-tabular border border-slate-200 bg-white rounded-lg focus:outline-none focus:border-indigo-600"
              />
              <div className="flex flex-wrap items-center justify-between gap-2">
                <div>
                  <input
                    ref={fileInputRef}
                    type="file"
                    accept=".xlsx,.xls,.csv"
                    onChange={handleImportJournalFile}
                    className="hidden"
                    id="journal-planned-file-upload"
                  />
                  <label
                    htmlFor="journal-planned-file-upload"
                    className="cursor-pointer px-3 py-1.5 rounded-lg border border-slate-200 bg-white hover:bg-slate-100 text-xs font-semibold text-slate-700 inline-flex items-center gap-1.5"
                  >
                    <Upload className="w-3.5 h-3.5 text-indigo-600" />
                    Unggah File Excel / CSV
                  </label>
                </div>
                <button
                  type="button"
                  onClick={handleImportPasteJournals}
                  className="px-3.5 py-1.5 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white text-xs font-semibold inline-flex items-center gap-1.5"
                >
                  <Plus className="w-3.5 h-3.5" />
                  Proses Unggah Teks
                </button>
              </div>
            </div>
          )}

          <div className="flex flex-wrap items-center justify-between gap-2 pt-2 border-t border-slate-100">
            <div className="flex flex-wrap items-center gap-2">
              <span className="text-xs text-slate-500">
                {selectedPlannedIds.size > 0
                  ? `${selectedPlannedIds.size} rencana dipilih`
                  : `Menampilkan ${filteredPlanned.length} rencana jurnal`}
              </span>
              {caps.canWriteJournals && actionableSelectedPlanned.length > 0 && (
                <button
                  type="button"
                  onClick={handleBulkCompletePlanned}
                  className="app-pressable px-3 py-1.5 rounded-lg bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-semibold inline-flex items-center gap-1.5 whitespace-nowrap"
                >
                  <CheckCircle2 className="w-3.5 h-3.5" />
                  Tandai Terlaksana ({actionableSelectedPlanned.length})
                </button>
              )}
            </div>
            <TableExportToolbar
              selectedCount={caps.canWriteJournals ? actionableSelectedPlanned.length : 0}
              onDeleteSelected={
                caps.canWriteJournals && actionableSelectedPlanned.length > 0
                  ? handleBulkDeletePlanned
                  : undefined
              }
              onDownloadTemplate={caps.canWriteJournals ? handleDownloadJournalTemplate : undefined}
              onExportXlsx={() => {
                const { headers, rows } = buildPlannedDataset();
                exportRowsToXlsx('Rencana Jurnal', headers, rows, `Rencana_Jurnal_${getTodayISO()}.xlsx`);
                onToast('success', 'Rencana jurnal diekspor ke XLSX.');
              }}
              onExportXls={() => {
                const { headers, rows } = buildPlannedDataset();
                exportRowsToXls('Rencana Jurnal', headers, rows, `Rencana_Jurnal_${getTodayISO()}.xls`);
                onToast('success', 'Rencana jurnal diekspor ke XLS.');
              }}
              onExportWord={(cfg) => {
                const { headers, rows } = buildPlannedDataset();
                exportDatasetToWordDoc({
                  db,
                  title: 'RENCANA JURNAL MENGAJAR GURU',
                  subtitle: `TA ${session.academicYear} · Semester ${session.semester}`,
                  headers,
                  rows,
                  filename: `Rencana_Jurnal_${getTodayISO()}.doc`,
                  orientation: cfg.orientation,
                  paperSize: cfg.paperSize,
                });
                onToast('success', 'Dokumen Word (.doc) Rencana Jurnal diunduh.');
              }}
              onExportPdf={(cfg) => {
                const { headers, rows } = buildPlannedDataset();
                exportDatasetToPdf({
                  db,
                  title: 'RENCANA JURNAL MENGAJAR GURU',
                  subtitle: `TA ${session.academicYear} · Semester ${session.semester}`,
                  headers,
                  rows,
                  filename: `Rencana_Jurnal_${getTodayISO()}.pdf`,
                  orientation: cfg.orientation,
                  paperSize: cfg.paperSize,
                });
                onToast('success', 'Dokumen PDF Rencana Jurnal diunduh.');
              }}
              onPrint={(cfg) => {
                const { headers, rows } = buildPlannedDataset();
                printDatasetExact({
                  db,
                  title: 'RENCANA JURNAL MENGAJAR GURU',
                  subtitle: `TA ${session.academicYear} · Semester ${session.semester}`,
                  headers,
                  rows,
                  orientation: cfg.orientation,
                  paperSize: cfg.paperSize,
                });
                onToast('info', 'Menyiapkan tampilan cetak rencana jurnal...');
              }}
            />
          </div>
        </div>

        {/* Mobile Card View Rencana Jurnal (< 768px) */}
        <div className="md:hidden">
          {filteredPlanned.length === 0 ? (
            <div className="px-4 py-10 text-center text-sm text-slate-500 space-y-2.5">
              <p>
                {plannedJournals.length === 0
                  ? 'Belum ada rencana jurnal. Klik "Buat Rencana" atau "Upload Rencana" untuk menyusun jurnal lebih awal.'
                  : plannedEmptyDiagnostic.selectedCls && !plannedSearch.trim()
                  ? `Belum ada rencana jurnal untuk kelas ${plannedEmptyDiagnostic.selectedCls} pada TA ${session.academicYear} · Semester ${session.semester}.`
                  : 'Tidak ada rencana jurnal yang cocok dengan filter saat ini.'}
              </p>
              <div className="flex flex-wrap items-center justify-center gap-2 pt-1">
                {plannedEmptyDiagnostic.selectedCls && plannedEmptyDiagnostic.completedForClass > 0 && (
                  <button
                    type="button"
                    onClick={() => {
                      setHistoryClassFilter(plannedEmptyDiagnostic.selectedCls);
                      setActiveSubMenu('history');
                    }}
                    className="px-3 py-1.5 rounded-lg bg-indigo-50 border border-indigo-200 text-indigo-700 text-xs font-semibold hover:bg-indigo-100"
                  >
                    Lihat {plannedEmptyDiagnostic.completedForClass} Riwayat Terlaksana{' '}
                    {plannedEmptyDiagnostic.selectedCls}
                  </button>
                )}
                {plannedJournals.length > 0 && (
                  <button
                    type="button"
                    onClick={() => {
                      setPlannedClassFilter('ALL');
                      setPlannedSearch('');
                    }}
                    className="px-3 py-1.5 rounded-lg bg-slate-100 border border-slate-200 text-slate-700 text-xs font-semibold hover:bg-slate-200"
                  >
                    Tampilkan Semua Kelas ({plannedJournals.length})
                  </button>
                )}
              </div>
            </div>
          ) : (
            <div className="divide-y divide-slate-100">
              <div className="px-4 py-2.5 bg-slate-50 flex items-center justify-between gap-2">
                <label className="inline-flex items-center gap-2 text-xs font-semibold text-slate-700 cursor-pointer min-h-[36px]">
                  <input
                    type="checkbox"
                    checked={
                      filteredPlanned.length > 0 &&
                      filteredPlanned.every((j) => selectedPlannedIds.has(j.id))
                    }
                    onChange={toggleSelectAllPlanned}
                    aria-label="Pilih semua rencana jurnal"
                    className="rounded border-slate-300 text-indigo-600 focus:ring-indigo-600 w-4 h-4"
                  />
                  <span>Pilih semua ({filteredPlanned.length})</span>
                </label>
              </div>
              {filteredPlanned.map((j) => {
                const checked = selectedPlannedIds.has(j.id);
                const canEditRow = caps.canWriteJournals && roleScope.canWriteJournalFor(j.className, j.subject);
                const isToday = j.date === getTodayISO();
                return (
                  <div
                    key={j.id}
                    className={`p-4 space-y-2.5 transition-colors ${checked ? 'bg-indigo-50/40' : ''}`}
                  >
                    <div className="flex items-start gap-2.5">
                      <input
                        type="checkbox"
                        checked={checked}
                        onChange={() => toggleSelectPlannedRow(j.id)}
                        aria-label={`Pilih rencana ${j.topic}`}
                        className="mt-1 rounded border-slate-300 text-indigo-600 focus:ring-indigo-600 w-4 h-4 shrink-0"
                      />
                      <div className="min-w-0 flex-1">
                        <div className="flex flex-wrap items-center gap-1.5 text-[11px]">
                          <span className="font-bold text-slate-900 tabular-nums">
                            {formatShortDateId(j.date)}
                          </span>
                          {isToday && (
                            <span className="px-1.5 py-0.5 rounded bg-emerald-100 text-emerald-800 font-bold">
                              Hari Ini
                            </span>
                          )}
                          <span className="px-1.5 py-0.5 rounded bg-slate-100 text-slate-600 font-semibold tabular-nums">
                            Jam {j.jamKe}
                          </span>
                          <span className="px-2 py-0.5 rounded bg-indigo-50 text-indigo-700 font-bold">
                            {j.className}
                          </span>
                          <span className="px-2 py-0.5 rounded bg-amber-100 text-amber-800 font-semibold">
                            Direncanakan
                          </span>
                        </div>
                        <p className="mt-1 text-xs font-semibold text-indigo-700">{j.subject}</p>
                        <p className="text-sm font-bold text-slate-900 mt-0.5">{j.topic}</p>
                        {j.activity && (
                          <p className="text-xs text-slate-500 mt-0.5 line-clamp-2">{j.activity}</p>
                        )}
                      </div>
                    </div>

                    {caps.canWriteJournals && canEditRow && (
                      <div className="flex flex-wrap items-center gap-2 pt-1">
                        <button
                          type="button"
                          onClick={() => handleStartEdit(j, { checkAndComplete: true })}
                          className="app-pressable flex-1 min-w-[140px] min-h-[44px] px-3 py-2 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-xs font-semibold text-white inline-flex items-center justify-center gap-1.5"
                        >
                          <ClipboardCheck className="w-3.5 h-3.5" />
                          <span>Cek &amp; Selesaikan</span>
                        </button>
                        <button
                          type="button"
                          onClick={() => handleQuickMarkCompleted(j)}
                          className="app-pressable min-h-[44px] px-3 py-2 rounded-lg border border-emerald-200 bg-emerald-50 hover:bg-emerald-100 text-xs font-semibold text-emerald-800 inline-flex items-center justify-center gap-1.5"
                        >
                          <CheckCircle2 className="w-3.5 h-3.5" />
                          <span>Selesai</span>
                        </button>
                        <button
                          type="button"
                          onClick={() => handleStartEdit(j)}
                          className="app-pressable min-h-[44px] px-3 py-2 rounded-lg border border-slate-200 text-xs font-semibold text-slate-700 hover:bg-slate-100 inline-flex items-center justify-center gap-1.5"
                        >
                          <Pencil className="w-3.5 h-3.5" />
                          <span>Edit</span>
                        </button>
                        <button
                          type="button"
                          onClick={() => handleSingleDelete(j)}
                          className="app-pressable min-h-[44px] px-3 py-2 rounded-lg border border-rose-200 text-xs font-semibold text-rose-700 hover:bg-rose-50 inline-flex items-center justify-center gap-1.5"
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

        {/* Desktop & Tablet Table View Rencana Jurnal (>= 768px) */}
        <div className="hidden md:block overflow-x-auto max-h-[420px] table-scroll">
          <table className="w-full text-left border-collapse text-sm">
            <thead className="sticky top-0 z-10 bg-slate-100 text-slate-700 text-xs font-semibold border-b border-slate-200">
              <tr>
                <th className="px-4 py-3 w-10">
                  <input
                    type="checkbox"
                    checked={
                      filteredPlanned.length > 0 &&
                      filteredPlanned.every((j) => selectedPlannedIds.has(j.id))
                    }
                    onChange={toggleSelectAllPlanned}
                    aria-label="Pilih semua rencana jurnal"
                    className="rounded border-slate-300 text-indigo-600 focus:ring-indigo-600"
                  />
                </th>
                <th className="px-4 py-3 whitespace-nowrap">Tanggal</th>
                <th className="px-4 py-3 whitespace-nowrap">Jam</th>
                <th className="px-4 py-3 whitespace-nowrap">Kelas</th>
                <th className="px-4 py-3 whitespace-nowrap">Mata Pelajaran</th>
                <th className="px-4 py-3 min-w-[240px]">Rencana Materi &amp; Kegiatan</th>
                <th className="px-4 py-3 whitespace-nowrap">Status</th>
                {caps.canWriteJournals && (
                  <th className="px-4 py-3 whitespace-nowrap text-right">Aksi</th>
                )}
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 text-slate-700">
              {filteredPlanned.length === 0 ? (
                <tr>
                  <td colSpan={caps.canWriteJournals ? 8 : 7} className="px-4 py-10 text-center text-sm text-slate-500">
                    <div className="space-y-2.5 max-w-xl mx-auto">
                      <p>
                        {plannedJournals.length === 0
                          ? 'Belum ada rencana jurnal. Klik "Buat Rencana" atau "Upload Rencana" untuk menyiapkan materi sebelum mengajar.'
                          : plannedEmptyDiagnostic.selectedCls && !plannedSearch.trim()
                          ? `Belum ada rencana jurnal untuk kelas ${plannedEmptyDiagnostic.selectedCls} pada TA ${session.academicYear} · Semester ${session.semester}.`
                          : 'Tidak ada rencana jurnal yang cocok dengan filter saat ini.'}
                      </p>
                      <div className="flex flex-wrap items-center justify-center gap-2 pt-1">
                        {plannedEmptyDiagnostic.selectedCls && plannedEmptyDiagnostic.completedForClass > 0 && (
                          <button
                            type="button"
                            onClick={() => {
                              setHistoryClassFilter(plannedEmptyDiagnostic.selectedCls);
                              setActiveSubMenu('history');
                            }}
                            className="px-3 py-1.5 rounded-lg bg-indigo-50 border border-indigo-200 text-indigo-700 text-xs font-semibold hover:bg-indigo-100"
                          >
                            Lihat {plannedEmptyDiagnostic.completedForClass} Riwayat Terlaksana{' '}
                            {plannedEmptyDiagnostic.selectedCls}
                          </button>
                        )}
                        {plannedJournals.length > 0 && (
                          <button
                            type="button"
                            onClick={() => {
                              setPlannedClassFilter('ALL');
                              setPlannedSearch('');
                            }}
                            className="px-3 py-1.5 rounded-lg bg-slate-100 border border-slate-200 text-slate-700 text-xs font-semibold hover:bg-slate-200"
                          >
                            Tampilkan Semua Kelas ({plannedJournals.length})
                          </button>
                        )}
                      </div>
                    </div>
                  </td>
                </tr>
              ) : (
                filteredPlanned.map((j) => {
                  const checked = selectedPlannedIds.has(j.id);
                  const canEditRow = caps.canWriteJournals && roleScope.canWriteJournalFor(j.className, j.subject);
                  const isToday = j.date === getTodayISO();
                  return (
                    <tr
                      key={j.id}
                      className={`hover:bg-slate-50/80 transition-colors ${
                        checked ? 'bg-indigo-50/40' : ''
                      }`}
                    >
                      <td className="px-4 py-3">
                        <input
                          type="checkbox"
                          checked={checked}
                          onChange={() => toggleSelectPlannedRow(j.id)}
                          aria-label={`Pilih rencana ${j.topic}`}
                          className="rounded border-slate-300 text-indigo-600 focus:ring-indigo-600"
                        />
                      </td>
                      <td className="px-4 py-3 whitespace-nowrap tabular-nums font-medium text-slate-900">
                        <div className="flex items-center gap-1.5">
                          <span>{formatShortDateId(j.date)}</span>
                          {isToday && (
                            <span className="px-1.5 py-0.5 rounded bg-emerald-100 text-emerald-800 text-[10px] font-bold">
                              Hari Ini
                            </span>
                          )}
                        </div>
                      </td>
                      <td className="px-4 py-3 whitespace-nowrap tabular-nums text-slate-600">
                        {j.jamKe}
                      </td>
                      <td className="px-4 py-3 whitespace-nowrap font-semibold text-slate-900">
                        {j.className}
                      </td>
                      <td className="px-4 py-3 whitespace-nowrap">{j.subject}</td>
                      <td className="px-4 py-3">
                        <p className="font-medium text-slate-900">{j.topic}</p>
                        <p className="text-xs text-slate-500 mt-0.5 line-clamp-1">{j.activity}</p>
                      </td>
                      <td className="px-4 py-3 whitespace-nowrap text-xs font-semibold text-amber-700">
                        Direncanakan
                      </td>
                      {caps.canWriteJournals && (
                        <td className="px-4 py-3 whitespace-nowrap text-right">
                          {canEditRow ? (
                            <div className="inline-flex items-center gap-1.5">
                              <button
                                type="button"
                                onClick={() => handleStartEdit(j, { checkAndComplete: true })}
                                className="px-2.5 py-1.5 rounded-md bg-indigo-600 hover:bg-indigo-700 text-white text-xs font-semibold inline-flex items-center gap-1 whitespace-nowrap"
                                title="Buka form untuk mengecek, mengedit, dan mengabsen siswa sebelum diselesaikan"
                              >
                                <ClipboardCheck className="w-3.5 h-3.5" />
                                Cek &amp; Selesaikan
                              </button>
                              <button
                                type="button"
                                onClick={() => handleQuickMarkCompleted(j)}
                                className="px-2.5 py-1.5 rounded-md border border-emerald-200 bg-emerald-50 hover:bg-emerald-100 text-emerald-800 text-xs font-medium inline-flex items-center gap-1 whitespace-nowrap"
                                title="Langsung tandai Terlaksana (semua siswa default Hadir)"
                              >
                                <CheckCircle2 className="w-3.5 h-3.5" />
                                Selesai
                              </button>
                              <button
                                type="button"
                                onClick={() => handleStartEdit(j)}
                                className="px-2.5 py-1.5 rounded-md border border-slate-200 text-xs font-medium text-slate-700 hover:bg-slate-100 inline-flex items-center gap-1"
                              >
                                <Pencil className="w-3.5 h-3.5" />
                                Edit
                              </button>
                              <button
                                type="button"
                                onClick={() => handleStartDuplicate(j, 'Direncanakan')}
                                className="px-2.5 py-1.5 rounded-md border border-indigo-200 text-xs font-medium text-indigo-700 bg-indigo-50/60 hover:bg-indigo-100 inline-flex items-center gap-1"
                                title="Salin rencana jurnal"
                              >
                                <Copy className="w-3.5 h-3.5" />
                              </button>
                              <button
                                type="button"
                                onClick={() => handleSingleDelete(j)}
                                className="px-2.5 py-1.5 rounded-md border border-rose-200 text-xs font-medium text-rose-700 hover:bg-rose-50 inline-flex items-center gap-1"
                                title="Hapus rencana jurnal ini"
                              >
                                <Trash2 className="w-3.5 h-3.5" />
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
      </section>
      )}

      {/* BAGIAN 3: LEGER KEHADIRAN PER KELAS (MENDATAR & EDITABLE INLINE) */}
      {activeSubMenu === 'ledger' && (
      <section className="bg-white border border-slate-200 rounded-xl overflow-hidden">
        <div className="px-4 sm:px-5 py-4 space-y-3 border-b border-slate-200">
          <div className="flex flex-col lg:flex-row lg:items-end lg:justify-between gap-3">
            <div className="min-w-0">
              <div className="flex flex-wrap items-center gap-2">
                <h2 className="text-base font-bold text-slate-900">
                  Leger Kehadiran per Kelas
                </h2>
                <span className="text-xs text-slate-500 tabular-nums">
                  · {ledgerClass || '-'} · {ledgerStudents.length} siswa · {ledgerJournals.length} pertemuan
                </span>
              </div>
              <p className="text-xs text-slate-500 mt-0.5">
                Klik tombol status untuk mengubah secara berurutan (H → S → I → A → D) atau tekan huruf H/S/I/A/D, lalu klik Simpan Perubahan
              </p>
            </div>

            <div className="grid grid-cols-1 min-[430px]:grid-cols-2 sm:flex sm:flex-wrap items-end gap-2.5 w-full lg:w-auto">
              <div className="w-full sm:w-auto">
                <label htmlFor="jrn-ledger-class" className="block text-[11px] font-semibold text-slate-600 mb-1">
                  Kelas
                </label>
                <select
                  id="jrn-ledger-class"
                  value={ledgerClass}
                  onChange={(e) => {
                    const nextCls = e.target.value;
                    confirmDiscardLedgerIfDirty(() => {
                      setLedgerClass(nextCls);
                      if (!nextCls) return;
                      const resolved = resolveSubjectForClass(
                        nextCls,
                        ledgerSubject === 'ALL' ? '' : ledgerSubject
                      );
                      if (resolved.nextSubject) {
                        setLedgerSubject(resolved.nextSubject);
                      } else if (resolved.matchedSubjects.length > 1) {
                        setLedgerSubject('');
                      }
                    });
                  }}
                  aria-label="Pilih kelas untuk leger kehadiran"
                  className="w-full sm:w-auto px-3 py-2 text-xs sm:text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                >
                  <option value="">--Pilih Kelas--</option>
                  {classOptions.map((c) => {
                    const special = isSpecialClass(c, settings.specialClassMemberships);
                    const memberCount = special
                      ? getSpecialClassMemberIds(c, settings.specialClassMemberships).length
                      : 0;
                    return (
                      <option key={c} value={c}>
                        {special ? `Kelas ${c} (Khusus · ${memberCount})` : `Kelas ${c}`}
                      </option>
                    );
                  })}
                </select>
              </div>

              <div className="w-full sm:w-auto">
                <label htmlFor="jrn-ledger-subject" className="block text-[11px] font-semibold text-slate-600 mb-1">
                  Mata Pelajaran
                </label>
                <select
                  id="jrn-ledger-subject"
                  value={ledgerSubject}
                  onChange={(e) => {
                    const nextSubject = e.target.value;
                    confirmDiscardLedgerIfDirty(() => setLedgerSubject(nextSubject));
                  }}
                  aria-label="Filter mata pelajaran leger"
                  className="w-full sm:w-auto px-3 py-2 text-xs sm:text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                >
                  <option value="">--Pilih Mapel--</option>
                  <option value="ALL">Semua Mata Pelajaran</option>
                  {subjectOptions.map((s) => (
                    <option key={s} value={s}>
                      {s}
                    </option>
                  ))}
                </select>
              </div>

              {caps.canWriteJournals && (
                <div className="min-[430px]:col-span-2 sm:col-span-1 flex flex-wrap items-center gap-2 w-full sm:w-auto">
                  <button
                    type="button"
                    onClick={openSingleAttImportModal}
                    className="app-pressable flex-1 sm:flex-none min-h-[44px] sm:min-h-0 px-3 py-2 rounded-lg border border-indigo-200 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 text-xs sm:text-sm font-semibold transition-colors inline-flex items-center justify-center gap-1.5 whitespace-nowrap"
                  >
                    <Upload className="w-4 h-4 shrink-0" />
                    <span>Impor Kehadiran</span>
                  </button>
                  <button
                    type="button"
                    onClick={handleSaveLedgerChanges}
                    disabled={!ledgerDirty || ledgerJournals.length === 0}
                    className={`app-pressable flex-1 sm:flex-none min-h-[44px] sm:min-h-0 px-4 py-2 rounded-lg text-xs sm:text-sm font-semibold transition-colors inline-flex items-center justify-center gap-1.5 whitespace-nowrap ${
                      ledgerDirty && ledgerJournals.length > 0
                        ? 'bg-indigo-600 hover:bg-indigo-700 text-white'
                        : 'bg-slate-100 text-slate-400 cursor-not-allowed'
                    }`}
                  >
                    <Save className="w-4 h-4" />
                    Simpan Perubahan
                  </button>
                </div>
              )}
            </div>
          </div>

          <div className="flex flex-wrap items-center justify-between gap-2 pt-2 border-t border-slate-100">
            <div className="flex flex-wrap items-center gap-2 text-xs text-slate-500">
              <span>
                {ledgerStudents.length} siswa · {ledgerJournals.length} pertemuan KBM ({!ledgerSubject || ledgerSubject === 'ALL' ? 'Semua Mapel' : ledgerSubject})
              </span>
              {assignedLedgerTeachers.length > 0 && (
                <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-indigo-50 border border-indigo-200 text-indigo-800 text-[11px] font-medium">
                  Guru Pengampu: {assignedLedgerTeachers.map((t) => t.name).join(', ')}
                </span>
              )}
            </div>
            <TableExportToolbar
              onDownloadTemplate={
                caps.canWriteJournals
                  ? () => {
                      if (ledgerClass) {
                        handleDownloadSingleAttTemplate(
                          ledgerClass,
                          ledgerSubject && ledgerSubject !== 'ALL' ? ledgerSubject : subjectOptions[0] || '',
                          'ledger'
                        );
                      } else {
                        openSingleAttImportModal();
                      }
                    }
                  : undefined
              }
              onExportXlsx={() => {
                const headers = ['No', 'NIS', 'NISN', 'Nama Siswa', ...ledgerJournals.map((j) => `${formatCompactDateId(j.date)} (${j.subject})`), 'H', 'S', 'I', 'A', 'D', '% Hadir'];
                const rows = ledgerStudents.map((st, idx) => {
                  const counts: Record<AttendanceStatus, number> = { H: 0, S: 0, I: 0, A: 0, D: 0 };
                  const vals = ledgerJournals.map((j) => {
                    const v = ledgerEdits[j.id]?.[st.id] ?? j.attendance[st.id]?.status ?? 'H';
                    counts[v] += 1;
                    return v;
                  });
                  const pct = ledgerJournals.length > 0 ? `${((counts.H / ledgerJournals.length) * 100).toFixed(0)}%` : '0%';
                  return [idx + 1, st.nis, st.nisn || '-', st.name, ...vals, counts.H, counts.S, counts.I, counts.A, counts.D, pct];
                });
                exportRowsToXlsx(`Leger ${ledgerClass}`, headers, rows, `Leger_Kehadiran_${ledgerClass}_${getTodayISO()}.xlsx`);
                onToast('success', `Leger kehadiran ${ledgerClass} diekspor ke XLSX.`);
              }}
              onExportXls={() => {
                const headers = ['No', 'NIS', 'NISN', 'Nama Siswa', ...ledgerJournals.map((j) => `${formatCompactDateId(j.date)} (${j.subject})`), 'H', 'S', 'I', 'A', 'D', '% Hadir'];
                const rows = ledgerStudents.map((st, idx) => {
                  const counts: Record<AttendanceStatus, number> = { H: 0, S: 0, I: 0, A: 0, D: 0 };
                  const vals = ledgerJournals.map((j) => {
                    const v = ledgerEdits[j.id]?.[st.id] ?? j.attendance[st.id]?.status ?? 'H';
                    counts[v] += 1;
                    return v;
                  });
                  const pct = ledgerJournals.length > 0 ? `${((counts.H / ledgerJournals.length) * 100).toFixed(0)}%` : '0%';
                  return [idx + 1, st.nis, st.nisn || '-', st.name, ...vals, counts.H, counts.S, counts.I, counts.A, counts.D, pct];
                });
                exportRowsToXls(`Leger ${ledgerClass}`, headers, rows, `Leger_Kehadiran_${ledgerClass}_${getTodayISO()}.xls`);
                onToast('success', `Leger kehadiran ${ledgerClass} diekspor ke XLS.`);
              }}
              onExportWord={(cfg) => {
                const headers = ['No', 'NIS', 'NISN', 'Nama Siswa', ...ledgerJournals.map((j) => formatCompactDateId(j.date)), 'H', 'S', 'I', 'A', 'D', '%'];
                const rows = ledgerStudents.map((st, idx) => {
                  const counts: Record<AttendanceStatus, number> = { H: 0, S: 0, I: 0, A: 0, D: 0 };
                  const vals = ledgerJournals.map((j) => {
                    const v = ledgerEdits[j.id]?.[st.id] ?? j.attendance[st.id]?.status ?? 'H';
                    counts[v] += 1;
                    return v;
                  });
                  const pct = ledgerJournals.length > 0 ? `${((counts.H / ledgerJournals.length) * 100).toFixed(0)}%` : '0%';
                  return [idx + 1, st.nis, st.nisn || '-', st.name, ...vals, counts.H, counts.S, counts.I, counts.A, counts.D, pct];
                });
                exportDatasetToWordDoc({
                  db,
                  title: `LEGER KEHADIRAN SISWA KELAS ${ledgerClass}`,
                  subtitle: `${!ledgerSubject || ledgerSubject === 'ALL' ? 'Semua Mata Pelajaran' : ledgerSubject} · TA ${session.academicYear}`,
                  headers,
                  rows,
                  filename: `Leger_Kehadiran_${ledgerClass}_${getTodayISO()}.doc`,
                  orientation: cfg.orientation,
                  paperSize: cfg.paperSize,
                });
                onToast('success', 'Dokumen Word (.doc) Leger Kehadiran diunduh.');
              }}
              onExportPdf={(cfg) => {
                const headers = ['No', 'NIS', 'NISN', 'Nama Siswa', ...ledgerJournals.map((j) => formatCompactDateId(j.date)), 'H', 'S', 'I', 'A', 'D', '%'];
                const rows = ledgerStudents.map((st, idx) => {
                  const counts: Record<AttendanceStatus, number> = { H: 0, S: 0, I: 0, A: 0, D: 0 };
                  const vals = ledgerJournals.map((j) => {
                    const v = ledgerEdits[j.id]?.[st.id] ?? j.attendance[st.id]?.status ?? 'H';
                    counts[v] += 1;
                    return v;
                  });
                  const pct = ledgerJournals.length > 0 ? `${((counts.H / ledgerJournals.length) * 100).toFixed(0)}%` : '0%';
                  return [idx + 1, st.nis, st.nisn || '-', st.name, ...vals, counts.H, counts.S, counts.I, counts.A, counts.D, pct];
                });
                exportDatasetToPdf({
                  db,
                  title: `LEGER KEHADIRAN SISWA KELAS ${ledgerClass}`,
                  subtitle: `${!ledgerSubject || ledgerSubject === 'ALL' ? 'Semua Mata Pelajaran' : ledgerSubject} · TA ${session.academicYear}`,
                  headers,
                  rows,
                  filename: `Leger_Kehadiran_${ledgerClass}_${getTodayISO()}.pdf`,
                  orientation: cfg.orientation,
                  paperSize: cfg.paperSize,
                });
                onToast('success', 'Dokumen PDF Leger Kehadiran diunduh.');
              }}
              onPrint={(cfg) => {
                const headers = ['No', 'NIS', 'NISN', 'Nama Siswa', ...ledgerJournals.map((j) => formatCompactDateId(j.date)), 'H', 'S', 'I', 'A', 'D', '%'];
                const rows = ledgerStudents.map((st, idx) => {
                  const counts: Record<AttendanceStatus, number> = { H: 0, S: 0, I: 0, A: 0, D: 0 };
                  const vals = ledgerJournals.map((j) => {
                    const v = ledgerEdits[j.id]?.[st.id] ?? j.attendance[st.id]?.status ?? 'H';
                    counts[v] += 1;
                    return v;
                  });
                  const pct = ledgerJournals.length > 0 ? `${((counts.H / ledgerJournals.length) * 100).toFixed(0)}%` : '0%';
                  return [idx + 1, st.nis, st.nisn || '-', st.name, ...vals, counts.H, counts.S, counts.I, counts.A, counts.D, pct];
                });
                printDatasetExact({
                  db,
                  title: `LEGER KEHADIRAN SISWA KELAS ${ledgerClass}`,
                  subtitle: `${!ledgerSubject || ledgerSubject === 'ALL' ? 'Semua Mata Pelajaran' : ledgerSubject} · TA ${session.academicYear}`,
                  headers,
                  rows,
                  orientation: cfg.orientation,
                  paperSize: cfg.paperSize,
                });
                onToast('info', `Menyiapkan tampilan cetak leger kehadiran ${ledgerClass}...`);
              }}
            />
          </div>
        </div>

        {ledgerDirty && ledgerJournals.length > 0 && (
          <div className="px-4 sm:px-5 py-2.5 bg-amber-50 border-b border-amber-200 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2 text-xs text-amber-900">
            <span>
              <strong>Perubahan presensi belum disimpan.</strong> Klik <strong>Simpan Perubahan</strong> sebelum berpindah kelas, mapel, atau menu.
            </span>
            {caps.canWriteJournals && (
              <button
                type="button"
                onClick={handleSaveLedgerChanges}
                className="app-pressable min-h-[36px] px-3 py-1 rounded-lg bg-amber-600 hover:bg-amber-700 text-white text-xs font-semibold inline-flex items-center justify-center gap-1.5 self-start sm:self-auto shrink-0"
              >
                <Save className="w-3.5 h-3.5" />
                Simpan Sekarang
              </button>
            )}
          </div>
        )}

        <div className="sm:hidden px-4 py-1.5 bg-indigo-50/70 border-b border-indigo-100 text-[11px] font-medium text-indigo-700">
          Geser tabel ke kiri/kanan untuk melihat seluruh pertemuan.
        </div>
        <div className="overflow-x-auto max-h-[420px] table-scroll">
          <table className="w-full text-left border-collapse text-xs sm:text-sm">
            <thead className="sticky top-0 z-20 bg-slate-100 text-slate-700 text-xs font-semibold border-b border-slate-200">
              <tr>
                <th className="sticky left-0 z-30 bg-slate-100 px-1.5 sm:px-3 py-3 w-8 sm:w-10 text-center border-r border-slate-200">
                  No
                </th>
                <th className="sticky left-8 sm:left-10 z-30 bg-slate-100 px-2 sm:px-3 py-3 min-w-[125px] max-w-[138px] sm:min-w-[170px] sm:max-w-none border-r border-slate-200">
                  Nama Siswa
                </th>
                <th className="px-2.5 py-3 whitespace-nowrap">NIS</th>
                <th className="px-2.5 py-3 whitespace-nowrap">NISN</th>
                {ledgerJournals.map((j) => (
                  <th
                    key={j.id}
                    className="px-2 py-2.5 text-center whitespace-nowrap min-w-[68px]"
                    title={`${formatShortDateId(j.date)} · ${j.subject} · ${j.topic}`}
                  >
                    <div className="tabular-nums font-bold text-slate-900">
                      {formatCompactDateId(j.date)}
                    </div>
                    <div className="text-[10px] font-normal text-slate-500 truncate max-w-[64px] mx-auto">
                      {j.subject}
                    </div>
                  </th>
                ))}
                <th className="px-2.5 py-3 text-center bg-emerald-50 text-emerald-800 border-l border-slate-200">H</th>
                <th className="px-2.5 py-3 text-center bg-amber-50 text-amber-800">S</th>
                <th className="px-2.5 py-3 text-center bg-sky-50 text-sky-800">I</th>
                <th className="px-2.5 py-3 text-center bg-rose-50 text-rose-800">A</th>
                <th className="px-2.5 py-3 text-center bg-violet-50 text-violet-800">D</th>
                <th className="px-3 py-3 text-right whitespace-nowrap bg-slate-100">% Hadir</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 text-slate-700">
              {!ledgerClass ? (
                <tr>
                  <td
                    colSpan={10 + ledgerJournals.length}
                    className="px-4 py-10 text-center text-sm text-slate-500"
                  >
                    Silakan pilih kelas terlebih dahulu untuk melihat leger kehadiran.
                  </td>
                </tr>
              ) : ledgerStudents.length === 0 ? (
                <tr>
                  <td
                    colSpan={10 + ledgerJournals.length}
                    className="px-4 py-10 text-center text-sm text-slate-500"
                  >
                    Belum ada siswa di kelas {ledgerClass}.
                  </td>
                </tr>
              ) : ledgerJournals.length === 0 ? (
                <tr>
                  <td
                    colSpan={10}
                    className="px-4 py-10 text-center text-sm text-slate-500"
                  >
                    Belum ada pertemuan KBM tercatat untuk kelas {ledgerClass}.
                  </td>
                </tr>
              ) : (
                ledgerStudents.map((st, idx) => {
                  const counts: Record<AttendanceStatus, number> = { H: 0, S: 0, I: 0, A: 0, D: 0 };
                  ledgerJournals.forEach((j) => {
                    const val = ledgerEdits[j.id]?.[st.id] ?? j.attendance[st.id]?.status ?? 'H';
                    counts[val] += 1;
                  });
                  const pct = ledgerJournals.length > 0 ? (counts.H / ledgerJournals.length) * 100 : 0;

                  return (
                    <tr key={st.id} className="hover:bg-slate-50/70">
                      <td className="sticky left-0 z-10 bg-white px-1.5 sm:px-3 py-2 text-center text-xs text-slate-500 tabular-nums border-r border-slate-200">
                        {idx + 1}
                      </td>
                      <td className="sticky left-8 sm:left-10 z-10 bg-white px-2 sm:px-3 py-2 font-medium text-slate-900 min-w-[125px] max-w-[138px] sm:min-w-[170px] sm:max-w-none border-r border-slate-200">
                        <button
                          type="button"
                          onClick={() => setDetailStudent(st)}
                          title="Klik untuk melihat detail informasi siswa"
                          className="text-left font-medium text-slate-900 hover:text-indigo-600 hover:underline cursor-pointer block truncate max-w-full sm:inline"
                        >
                          {st.name}
                        </button>
                        {st.className !== ledgerClass && (
                          <span className="mt-0.5 sm:mt-0 sm:ml-1.5 inline-block px-1.5 py-0.5 rounded bg-slate-100 text-slate-600 text-[10px] font-semibold">
                            Asal: {st.className}
                          </span>
                        )}
                      </td>
                      <td className="px-2.5 py-2 text-xs font-mono-tabular text-slate-600 whitespace-nowrap">
                        {st.nis}
                      </td>
                      <td className="px-2.5 py-2 text-xs font-mono-tabular text-slate-600 whitespace-nowrap">
                        {st.nisn || '-'}
                      </td>
                      {ledgerJournals.map((j) => {
                        const val = ledgerEdits[j.id]?.[st.id] ?? j.attendance[st.id]?.status ?? 'H';
                        const meta = ATTENDANCE_STATUS_META[val];
                        const editable = canEditLedgerCell(j);
                        return (
                          <td key={j.id} className="px-1.5 py-1.5 text-center">
                            {editable ? (
                              <button
                                type="button"
                                onClick={() => handleCycleLedgerCell(j.id, st.id)}
                                onKeyDown={(e) => {
                                  const key = e.key.toUpperCase();
                                  if (['H', 'S', 'I', 'A', 'D'].includes(key)) {
                                    e.preventDefault();
                                    handleLedgerCellChange(j.id, st.id, key);
                                  }
                                }}
                                title="Klik untuk ganti status (H → S → I → A → D) atau tekan huruf H/S/I/A/D"
                                aria-label={`Status ${st.name} tanggal ${j.date}: ${val}. Klik untuk ubah`}
                                className={`inline-flex items-center justify-center w-9 h-8 text-center text-xs font-bold uppercase rounded border cursor-pointer select-none transition-transform active:scale-95 hover:brightness-95 focus:outline-none focus:ring-2 focus:ring-indigo-600/30 ${meta.bg} ${meta.text} ${meta.border}`}
                              >
                                {val}
                              </button>
                            ) : (
                              <span
                                className={`inline-flex items-center justify-center w-9 h-8 text-xs font-bold uppercase rounded border ${meta.bg} ${meta.text} ${meta.border}`}
                                title="Mode baca-saja"
                              >
                                {val}
                              </span>
                            )}
                          </td>
                        );
                      })}
                      <td className="px-2.5 py-2 text-center tabular-nums font-semibold text-emerald-700 border-l border-slate-200">
                        {counts.H}
                      </td>
                      <td className="px-2.5 py-2 text-center tabular-nums text-amber-700">{counts.S}</td>
                      <td className="px-2.5 py-2 text-center tabular-nums text-sky-700">{counts.I}</td>
                      <td className="px-2.5 py-2 text-center tabular-nums text-rose-700">{counts.A}</td>
                      <td className="px-2.5 py-2 text-center tabular-nums text-violet-700">{counts.D}</td>
                      <td className="px-3 py-2 text-right tabular-nums font-bold text-slate-900 whitespace-nowrap">
                        {pct.toFixed(0)}%
                      </td>
                    </tr>
                  );
                })
              )}
            </tbody>
          </table>
        </div>
      </section>
      )}

      <FormModal
        open={formModalOpen}
        title={
          checkingPlanned
            ? 'Cek & Selesaikan Rencana Jurnal'
            : editingId
            ? formStatus === 'Direncanakan'
              ? 'Edit Rencana Jurnal Mengajar'
              : 'Edit Jurnal & Presensi Pertemuan'
            : formStatus === 'Direncanakan'
            ? 'Rencana Jurnal Mengajar Baru'
            : 'Form Jurnal & Presensi Pertemuan'
        }
        subtitle={
          checkingPlanned
            ? 'Periksa materi, kegiatan, dan kehadiran siswa lalu simpan sebagai Terlaksana'
            : 'Catat materi pembelajaran dan status kehadiran siswa atau simpan sebagai rencana terlebih dahulu'
        }
        maxWidthClass="max-w-5xl"
        onClose={() => {
          clearFormDraft(draftStorageKey);
          setFormModalOpen(false);
          resetForm();
        }}
      >
        <form onSubmit={handleSaveJournal} className="p-5 space-y-5">
          {checkingPlanned && (
            <div className="rounded-xl border border-indigo-200 bg-indigo-50/70 px-4 py-2.5 text-xs text-indigo-900 flex items-start gap-2">
              <ClipboardCheck className="w-4 h-4 text-indigo-600 shrink-0 mt-0.5" />
              <span>
                <strong>Mode Cek Rencana Jurnal:</strong> Silakan periksa kembali materi, kegiatan, dan status presensi siswa di bawah ini, lalu klik <strong>Simpan &amp; Tandai Terlaksana</strong>.
              </span>
            </div>
          )}

          <div className="flex flex-wrap items-center justify-between gap-3 pb-3 border-b border-slate-100">
            <div>
              <p className="text-xs font-semibold text-slate-700">Status Pelaksanaan Jurnal</p>
              <p className="text-[11px] text-slate-500">
                Simpan sebagai <strong>Direncanakan</strong> jika baru disiapkan sebelumnya, atau <strong>Terlaksana</strong> saat pengisian di kelas.
              </p>
            </div>
            <div className="inline-flex rounded-lg border border-slate-200 bg-slate-50 p-0.5">
              <button
                type="button"
                onClick={() => setFormStatus('Direncanakan')}
                className={`px-3 py-1.5 rounded-md text-xs font-semibold transition-colors whitespace-nowrap ${
                  formStatus === 'Direncanakan'
                    ? 'bg-amber-500 text-white shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                Direncanakan (Draft)
              </button>
              <button
                type="button"
                onClick={() => setFormStatus('Terlaksana')}
                className={`px-3 py-1.5 rounded-md text-xs font-semibold transition-colors whitespace-nowrap ${
                  formStatus === 'Terlaksana'
                    ? 'bg-indigo-600 text-white shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                Terlaksana (Selesai)
              </button>
            </div>
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
            <div>
              <label htmlFor="j-date" className="block text-xs font-semibold text-slate-700 mb-1.5">
                Tanggal Pertemuan
              </label>
              <input
                id="j-date"
                type="date"
                value={date}
                onChange={(e) => setDate(e.target.value)}
                className="w-full px-3 py-2 text-sm border border-slate-200 rounded-lg focus:outline-none focus:ring-2 focus:ring-indigo-600/20 focus:border-indigo-600"
              />
            </div>

            <div>
              <label htmlFor="j-jam" className="block text-xs font-semibold text-slate-700 mb-1.5">
                Jam Ke-
              </label>
              <JamKeSelect
                id="j-jam"
                value={jamKe}
                onChange={setJamKe}
                extraOptions={journals.map((j) => j.jamKe)}
              />
            </div>

            <div>
              <label htmlFor="j-class" className="block text-xs font-semibold text-slate-700 mb-1.5">
                Kelas
              </label>
              <select
                id="j-class"
                value={className}
                onChange={(e) => {
                  const nextCls = e.target.value;
                  setClassName(nextCls);
                  setSubject(resolveSubjectForClass(nextCls, subject).nextSubject);
                }}
                className="w-full px-3 py-2 text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:ring-2 focus:ring-indigo-600/20 focus:border-indigo-600"
              >
                <option value="">--Pilih Kelas--</option>
                {classOptions.map((c) => {
                  const special = isSpecialClass(c, settings.specialClassMemberships);
                  const memberCount = special
                    ? getSpecialClassMemberIds(c, settings.specialClassMemberships).length
                    : 0;
                  return (
                    <option key={c} value={c}>
                      {special ? `${c} (Khusus · ${memberCount})` : c}
                    </option>
                  );
                })}
              </select>
            </div>

            <div>
              <label htmlFor="j-subject" className="block text-xs font-semibold text-slate-700 mb-1.5">
                Mata Pelajaran <span className="text-rose-600">*</span>
              </label>
              <select
                id="j-subject"
                value={subject}
                onChange={(e) => setSubject(e.target.value)}
                className="w-full px-3 py-2 text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:ring-2 focus:ring-indigo-600/20 focus:border-indigo-600"
              >
                <option value="">--Pilih Mapel--</option>
                {formMatchedSubjects.length > 1 ? (
                  <>
                    <optgroup label={`Mapel Diampu di ${className}`}>
                      {formMatchedSubjects.map((subj) => (
                        <option key={`m-${subj}`} value={subj}>
                          {subj}
                        </option>
                      ))}
                    </optgroup>
                    {subjectOptions.some(
                      (s) => !formMatchedSubjects.some((m) => m.toLowerCase() === s.toLowerCase())
                    ) && (
                      <optgroup label="Mapel Lainnya">
                        {subjectOptions
                          .filter(
                            (s) => !formMatchedSubjects.some((m) => m.toLowerCase() === s.toLowerCase())
                          )
                          .map((subj) => (
                            <option key={subj} value={subj}>
                              {subj}
                            </option>
                          ))}
                      </optgroup>
                    )}
                  </>
                ) : (
                  subjectOptions.map((subj) => (
                    <option key={subj} value={subj}>
                      {subj}
                    </option>
                  ))
                )}
              </select>
            </div>
          </div>

          <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
            <div>
              <label htmlFor="j-topic" className="block text-xs font-semibold text-slate-700 mb-1.5">
                Materi Pokok <span className="text-rose-600">*</span>
              </label>
              <input
                id="j-topic"
                type="text"
                value={topic}
                onChange={(e) => setTopic(e.target.value)}
                placeholder="Tuliskan topik / materi pokok pertemuan"
                className="w-full px-3 py-2 text-sm border border-slate-200 rounded-lg focus:outline-none focus:ring-2 focus:ring-indigo-600/20 focus:border-indigo-600"
              />
            </div>

            <div>
              <label htmlFor="j-activity" className="block text-xs font-semibold text-slate-700 mb-1.5">
                Kegiatan Pembelajaran
              </label>
              <textarea
                id="j-activity"
                rows={2}
                value={activity}
                onChange={(e) => setActivity(e.target.value)}
                placeholder="Ringkasan metode, aktivitas diskusi, atau tugas yang diberikan"
                className="w-full px-3 py-2 text-sm border border-slate-200 rounded-lg focus:outline-none focus:ring-2 focus:ring-indigo-600/20 focus:border-indigo-600"
              />
            </div>
          </div>

          {className && (
            <div className="border border-slate-200 rounded-xl overflow-hidden">
              <div className="px-4 py-3 bg-slate-50 border-b border-slate-200 flex flex-wrap items-center justify-between gap-3">
                <div className="text-xs text-slate-700 flex flex-wrap items-center gap-x-2 gap-y-1">
                  <span className="font-bold text-slate-900">Daftar Presensi Kelas {className}</span>
                  <span className="text-slate-400">·</span>
                  <span className="tabular-nums">
                    {studentsInSelectedClass.length} siswa (H:{formSummary.H} · S:{formSummary.S} · I:{formSummary.I} · A:{formSummary.A} · D:{formSummary.D})
                  </span>
                  {assignedFormTeachers.length > 0 && (
                    <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-indigo-50 border border-indigo-200 text-indigo-800 text-[11px] font-medium">
                      Guru Pengampu: {assignedFormTeachers.map((t) => t.name).join(', ')}
                    </span>
                  )}
                </div>
                <button
                  type="button"
                  onClick={handleSetAllPresent}
                  className="app-pressable min-h-[44px] sm:min-h-0 px-3 py-2 sm:py-1.5 rounded-lg bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-semibold transition-colors inline-flex items-center gap-1.5 whitespace-nowrap"
                >
                  <CheckCheck className="w-3.5 h-3.5" />
                  Set Semua Hadir (H)
                </button>
              </div>

              {studentsInSelectedClass.length === 0 ? (
                <div className="p-6 text-center text-sm text-slate-500">
                  Belum ada siswa terdaftar di kelas {className}. Tambahkan siswa pada menu Data Siswa terlebih dahulu.
                </div>
              ) : (
                <>
                  {/* Mobile Attendance Cards (< 768px) */}
                  <div className="md:hidden divide-y divide-slate-100 max-h-[360px] overflow-y-auto table-scroll">
                    {studentsInSelectedClass.map((st, idx) => {
                      const rec = attendanceMap[st.id] ?? { status: 'H', note: '' };
                      return (
                        <div key={st.id} className="p-3.5 space-y-2.5">
                          <div className="flex items-start justify-between gap-2">
                            <div className="min-w-0">
                              <button
                                type="button"
                                onClick={() => setDetailStudent(st)}
                                className="text-left text-sm font-bold text-slate-900 hover:text-indigo-600 hover:underline"
                              >
                                {idx + 1}. {st.name}
                              </button>
                              <p className="text-[11px] font-mono-tabular text-slate-500">
                                NIS: {st.nis}{st.nisn ? ` · NISN: ${st.nisn}` : ''}
                                {st.className !== className ? ` · Asal: ${st.className}` : ''}
                              </p>
                            </div>
                          </div>
                          <div className="grid grid-cols-5 gap-1.5" role="radiogroup" aria-label={`Status ${st.name}`}>
                            {STATUS_KEYS.map((key) => {
                              const meta = ATTENDANCE_STATUS_META[key];
                              const checked = rec.status === key;
                              return (
                                <label
                                  key={key}
                                  className={`app-pressable cursor-pointer min-h-[42px] rounded-lg border text-xs font-bold flex items-center justify-center transition-colors select-none ${
                                    checked
                                      ? meta.activeBg
                                      : `${meta.bg} ${meta.text} ${meta.border} hover:opacity-90`
                                  }`}
                                  title={meta.label}
                                >
                                  <input
                                    type="radio"
                                    name={`att-mob-${st.id}`}
                                    value={key}
                                    checked={checked}
                                    onChange={() =>
                                      setAttendanceMap((prev) => ({
                                        ...prev,
                                        [st.id]: { ...rec, status: key },
                                      }))
                                    }
                                    className="sr-only"
                                  />
                                  {key}
                                </label>
                              );
                            })}
                          </div>
                          <input
                            type="text"
                            value={rec.note}
                            onChange={(e) =>
                              setAttendanceMap((prev) => ({
                                ...prev,
                                [st.id]: { ...rec, note: e.target.value },
                              }))
                            }
                            placeholder="Keterangan (opsional: alasan izin/sakit...)"
                            className="w-full px-3 py-2 text-xs border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600"
                          />
                        </div>
                      );
                    })}
                  </div>

                  {/* Desktop Attendance Table (>= 768px) */}
                  <div className="hidden md:block overflow-x-auto max-h-[320px] table-scroll">
                    <table className="w-full text-left border-collapse text-sm">
                      <thead className="sticky top-0 z-10 bg-slate-100 text-slate-700 text-xs font-semibold border-b border-slate-200">
                        <tr>
                          <th className="px-3 py-2.5 w-10 text-center">No</th>
                          <th className="px-3 py-2.5 whitespace-nowrap">NIS</th>
                          <th className="px-3 py-2.5 whitespace-nowrap">NISN</th>
                          <th className="px-3 py-2.5 min-w-[180px]">Nama Siswa</th>
                          <th className="px-3 py-2.5 whitespace-nowrap">Status Kehadiran</th>
                          <th className="px-3 py-2.5 min-w-[200px]">Keterangan</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-100">
                        {studentsInSelectedClass.map((st, idx) => {
                          const rec = attendanceMap[st.id] ?? { status: 'H', note: '' };
                          return (
                            <tr key={st.id} className="hover:bg-slate-50/70">
                              <td className="px-3 py-2 text-center text-xs text-slate-500 tabular-nums">
                                {idx + 1}
                              </td>
                              <td className="px-3 py-2 text-xs font-mono-tabular text-slate-600 whitespace-nowrap">
                                {st.nis}
                              </td>
                              <td className="px-3 py-2 text-xs font-mono-tabular text-slate-600 whitespace-nowrap">
                                {st.nisn || '-'}
                              </td>
                              <td className="px-3 py-2 font-medium text-slate-900 whitespace-nowrap">
                                <button
                                  type="button"
                                  onClick={() => setDetailStudent(st)}
                                  title="Klik untuk melihat detail informasi siswa"
                                  className="text-left font-medium text-slate-900 hover:text-indigo-600 hover:underline cursor-pointer"
                                >
                                  {st.name}
                                </button>
                                {st.className !== className && (
                                  <span className="ml-1.5 inline-block px-1.5 py-0.5 rounded bg-slate-100 text-slate-600 text-[10px] font-semibold">
                                    Asal: {st.className}
                                  </span>
                                )}
                              </td>
                              <td className="px-3 py-2 whitespace-nowrap">
                                <div className="inline-flex items-center gap-1.5" role="radiogroup" aria-label={`Status ${st.name}`}>
                                  {STATUS_KEYS.map((key) => {
                                    const meta = ATTENDANCE_STATUS_META[key];
                                    const checked = rec.status === key;
                                    return (
                                      <label
                                        key={key}
                                        className={`cursor-pointer px-2.5 py-1 rounded-md border text-xs font-semibold transition-colors select-none ${
                                          checked
                                            ? meta.activeBg
                                            : `${meta.bg} ${meta.text} ${meta.border} hover:opacity-90`
                                        }`}
                                        title={meta.label}
                                      >
                                        <input
                                          type="radio"
                                          name={`att-${st.id}`}
                                          value={key}
                                          checked={checked}
                                          onChange={() =>
                                            setAttendanceMap((prev) => ({
                                              ...prev,
                                              [st.id]: { ...rec, status: key },
                                            }))
                                          }
                                          className="sr-only"
                                        />
                                        {key}
                                      </label>
                                    );
                                  })}
                                </div>
                              </td>
                              <td className="px-3 py-2">
                                <input
                                  type="text"
                                  value={rec.note}
                                  onChange={(e) =>
                                    setAttendanceMap((prev) => ({
                                      ...prev,
                                      [st.id]: { ...rec, note: e.target.value },
                                    }))
                                  }
                                  placeholder="Opsional: alasan izin/sakit..."
                                  className="w-full px-2.5 py-1.5 text-xs border border-slate-200 rounded-md focus:outline-none focus:border-indigo-600"
                                />
                              </td>
                            </tr>
                          );
                        })}
                      </tbody>
                    </table>
                  </div>
                </>
              )}
            </div>
          )}

          <div className="flex flex-col-reverse sm:flex-row sm:items-center sm:justify-end gap-2.5 pt-2 border-t border-slate-100">
            <button
              type="button"
              onClick={() => {
                clearFormDraft(draftStorageKey);
                resetForm();
                setFormModalOpen(false);
              }}
              className="app-pressable min-h-[44px] sm:min-h-0 px-4 py-2 rounded-lg border border-slate-200 text-sm font-medium text-slate-700 hover:bg-slate-50 transition-colors w-full sm:w-auto justify-center"
            >
              Batal
            </button>
            <button
              type="button"
              onClick={() => resetForm(formStatus)}
              className="app-pressable min-h-[44px] sm:min-h-0 px-4 py-2 rounded-lg border border-slate-200 text-sm font-medium text-slate-700 hover:bg-slate-50 transition-colors w-full sm:w-auto justify-center"
            >
              Reset Form
            </button>
            {(!editingId || checkingPlanned || formStatus === 'Direncanakan') ? (
              <>
                <button
                  type="button"
                  onClick={() => submitJournalWithStatus('Direncanakan')}
                  className="app-pressable min-h-[44px] sm:min-h-0 px-4 py-2 rounded-lg border border-amber-300 bg-amber-50 hover:bg-amber-100 text-amber-900 text-sm font-semibold transition-colors inline-flex items-center justify-center gap-2 w-full sm:w-auto whitespace-nowrap"
                >
                  <CalendarClock className="w-4 h-4 shrink-0" />
                  <span>Simpan sebagai Rencana</span>
                </button>
                <button
                  type="button"
                  onClick={() => submitJournalWithStatus('Terlaksana')}
                  className="app-pressable min-h-[44px] sm:min-h-0 px-5 py-2 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white text-sm font-semibold transition-colors inline-flex items-center justify-center gap-2 w-full sm:w-auto whitespace-nowrap"
                >
                  <CheckCircle2 className="w-4 h-4 shrink-0" />
                  <span>Simpan &amp; Tandai Terlaksana</span>
                </button>
              </>
            ) : (
              <button
                type="submit"
                className="app-pressable min-h-[44px] sm:min-h-0 px-5 py-2 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white text-sm font-semibold transition-colors inline-flex items-center justify-center gap-2 w-full sm:w-auto whitespace-nowrap"
              >
                <Save className="w-4 h-4 shrink-0" />
                <span>Simpan Perubahan Jurnal</span>
              </button>
            )}
          </div>
        </form>
      </FormModal>

      <FormModal
        open={singleAttImportOpen}
        title="Impor & Template Kehadiran Siswa"
        subtitle={`TA ${session.academicYear} · Semester ${session.semester} — Unduh template Excel (.xlsx) dan impor status kehadiran (H/S/I/A/D)`}
        maxWidthClass="max-w-2xl"
        onClose={() => setSingleAttImportOpen(false)}
      >
        <div className="p-4 sm:p-5 space-y-4">
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
            <div>
              <label htmlFor="att-imp-cls" className="block text-[11px] font-semibold text-slate-600 mb-1">
                Kelas
              </label>
              <select
                id="att-imp-cls"
                value={singleAttClass}
                onChange={(e) => {
                  const nextCls = e.target.value;
                  setSingleAttClass(nextCls);
                  if (nextCls) {
                    const resolved = resolveSubjectForClass(nextCls, singleAttSubject);
                    if (resolved.nextSubject) setSingleAttSubject(resolved.nextSubject);
                  }
                }}
                className="w-full px-3 py-2 text-xs sm:text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
              >
                <option value="">--Pilih Kelas--</option>
                {classOptions.map((c) => (
                  <option key={c} value={c}>
                    {c}
                  </option>
                ))}
              </select>
            </div>

            <div>
              <label htmlFor="att-imp-subj" className="block text-[11px] font-semibold text-slate-600 mb-1">
                Mata Pelajaran
              </label>
              <select
                id="att-imp-subj"
                value={singleAttSubject}
                onChange={(e) => setSingleAttSubject(e.target.value)}
                className="w-full px-3 py-2 text-xs sm:text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
              >
                <option value="">--Pilih Mapel--</option>
                {singleAttClassSubjects.map((s) => (
                  <option key={s} value={s}>
                    {s}
                  </option>
                ))}
              </select>
            </div>
          </div>

          <div>
            <span className="block text-[11px] font-semibold text-slate-600 mb-1">
              Format Impor Kehadiran
            </span>
            <div className="grid grid-cols-2 gap-1 p-1 rounded-lg bg-slate-100 border border-slate-200">
              <button
                type="button"
                onClick={() => setSingleAttMode('single')}
                className={`px-2 py-1.5 rounded-md text-xs font-semibold transition-colors whitespace-nowrap ${
                  singleAttMode === 'single'
                    ? 'bg-white text-indigo-700 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                1 Pertemuan (Tanggal &amp; Jam)
              </button>
              <button
                type="button"
                onClick={() => setSingleAttMode('ledger')}
                className={`px-2 py-1.5 rounded-md text-xs font-semibold transition-colors whitespace-nowrap ${
                  singleAttMode === 'ledger'
                    ? 'bg-white text-indigo-700 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                Leger (Banyak Tanggal)
              </button>
            </div>
          </div>

          {singleAttMode === 'single' ? (
            <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
              <div>
                <label htmlFor="att-imp-date" className="block text-[11px] font-semibold text-slate-600 mb-1">
                  Tanggal Pertemuan
                </label>
                <input
                  id="att-imp-date"
                  type="date"
                  value={singleAttDate}
                  onChange={(e) => setSingleAttDate(e.target.value)}
                  className="w-full px-3 py-2 text-xs sm:text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                />
              </div>
              <div>
                <label htmlFor="att-imp-jam" className="block text-[11px] font-semibold text-slate-600 mb-1">
                  Jam Ke-
                </label>
                <JamKeSelect
                  id="att-imp-jam"
                  value={singleAttJamKe}
                  onChange={setSingleAttJamKe}
                  extraOptions={journals.map((j) => j.jamKe)}
                />
              </div>
              <div>
                <label htmlFor="att-imp-topic" className="block text-[11px] font-semibold text-slate-600 mb-1">
                  Materi Pokok (Opsional)
                </label>
                <input
                  id="att-imp-topic"
                  type="text"
                  value={singleAttTopic}
                  onChange={(e) => setSingleAttTopic(e.target.value)}
                  placeholder="Default: Pertemuan KBM"
                  className="w-full px-3 py-2 text-xs sm:text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                />
              </div>
            </div>
          ) : (
            <div className="px-3 py-2.5 rounded-lg bg-indigo-50/70 border border-indigo-200 text-xs text-indigo-900">
              <strong>Mode Leger Banyak Tanggal:</strong> Setiap kolom tanggal pada template Excel (mis. <span className="font-mono-tabular">2026-12-13 · Jam 1-2</span>) akan otomatis dicocokkan atau dibuatkan pertemuan baru di kelas {singleAttClass || '-'}.
              {singleAttExistingLedgerJournals.length > 0 && (
                <span className="block text-[11px] text-indigo-700 mt-0.5">
                  Terdeteksi {singleAttExistingLedgerJournals.length} pertemuan tersimpan yang langsung dimasukkan ke template.
                </span>
              )}
            </div>
          )}

          <div className="flex flex-wrap items-center justify-between gap-2">
            <button
              type="button"
              onClick={() => handleDownloadSingleAttTemplate()}
              disabled={!singleAttClass}
              className="app-pressable min-h-[42px] sm:min-h-0 px-3.5 py-2 rounded-lg border border-emerald-200 bg-emerald-50 hover:bg-emerald-100 text-xs font-semibold text-emerald-800 inline-flex items-center gap-1.5 whitespace-nowrap disabled:opacity-50"
            >
              <FileSpreadsheet className="w-4 h-4 text-emerald-600" />
              Unduh Template (.xlsx)
            </button>

            <div>
              <input
                ref={singleAttFileInputRef}
                type="file"
                accept=".xlsx,.xls,.csv"
                onChange={handleSingleAttImportFile}
                className="hidden"
                id="single-att-file-upload"
              />
              <label
                htmlFor="single-att-file-upload"
                className="app-pressable min-h-[42px] sm:min-h-0 cursor-pointer px-3.5 py-2 rounded-lg border border-indigo-200 bg-indigo-50 hover:bg-indigo-100 text-xs font-semibold text-indigo-700 inline-flex items-center gap-1.5 whitespace-nowrap"
              >
                <Upload className="w-4 h-4" />
                Unggah Excel / CSV
              </label>
            </div>
          </div>

          <div className="space-y-1.5">
            <p className="text-xs text-slate-600">
              Atau tempel langsung baris data dari Excel (kode status: <strong>H / S / I / A / D</strong>):
            </p>
            <textarea
              rows={4}
              value={singleAttPasteText}
              onChange={(e) => setSingleAttPasteText(e.target.value)}
              placeholder={
                singleAttMode === 'ledger'
                  ? 'NIS\tNama Siswa\t2026-12-13\t2026-12-14\n25001\tAhmad\tH\tS'
                  : 'NIS\tNama Siswa\tStatus\tKeterangan\n25001\tAhmad\tS\tDemam'
              }
              className="w-full px-3 py-2 text-xs font-mono-tabular border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600"
            />
          </div>

          <div className="flex flex-col-reverse sm:flex-row sm:justify-end gap-2 pt-2 border-t border-slate-100">
            <button
              type="button"
              onClick={() => setSingleAttImportOpen(false)}
              className="app-pressable min-h-[44px] sm:min-h-0 px-4 py-2 rounded-lg border border-slate-200 text-sm font-medium text-slate-700 hover:bg-slate-50 w-full sm:w-auto justify-center"
            >
              Tutup
            </button>
            <button
              type="button"
              onClick={() => {
                const rows = splitAttendancePasteText(singleAttPasteText);
                if (rows.length === 0) {
                  onToast('error', 'Tempelkan baris data kehadiran terlebih dahulu atau unggah file Excel.');
                  return;
                }
                applySingleClassAttendanceRows(rows, 'teks tempel');
              }}
              disabled={!singleAttClass}
              className="app-pressable min-h-[44px] sm:min-h-0 px-4 py-2 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white text-sm font-semibold transition-colors inline-flex items-center justify-center gap-1.5 whitespace-nowrap w-full sm:w-auto disabled:opacity-50"
            >
              <Plus className="w-4 h-4" />
              Terapkan Impor Kehadiran
            </button>
          </div>
        </div>
      </FormModal>

      <FormModal
        open={multiAttImportOpen}
        title="Impor & Template Kehadiran Banyak Kelas Sekaligus"
        subtitle={`TA ${session.academicYear} · Semester ${session.semester} — Unduh 1 template gabungan atau unggah file Excel/CSV (1 sheet kolom Kelas maupun multi-sheet per kelas)`}
        maxWidthClass="max-w-3xl"
        onClose={() => setMultiAttImportOpen(false)}
      >
        <div className="p-4 sm:p-5 space-y-4">
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
            <div>
              <label htmlFor="multi-att-subj" className="block text-[11px] font-semibold text-slate-600 mb-1">
                Mata Pelajaran
              </label>
              <select
                id="multi-att-subj"
                value={multiAttSubject}
                onChange={(e) => handleMultiAttSubjectChange(e.target.value)}
                className="w-full px-3 py-2 text-xs sm:text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
              >
                <option value="">--Pilih Mapel--</option>
                {subjectOptions.map((s) => (
                  <option key={s} value={s}>
                    {s}
                  </option>
                ))}
              </select>
            </div>

            <div>
              <span className="block text-[11px] font-semibold text-slate-600 mb-1">
                Mode Impor Banyak Kelas
              </span>
              <div className="grid grid-cols-2 gap-1 p-1 rounded-lg bg-slate-100 border border-slate-200">
                <button
                  type="button"
                  onClick={() => setMultiAttMode('single')}
                  className={`px-2 py-1.5 rounded-md text-xs font-semibold transition-colors whitespace-nowrap ${
                    multiAttMode === 'single'
                      ? 'bg-white text-indigo-700 shadow-xs'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  1 Pertemuan
                </button>
                <button
                  type="button"
                  onClick={() => setMultiAttMode('ledger')}
                  className={`px-2 py-1.5 rounded-md text-xs font-semibold transition-colors whitespace-nowrap ${
                    multiAttMode === 'ledger'
                      ? 'bg-white text-indigo-700 shadow-xs'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  Leger Banyak Tanggal
                </button>
              </div>
            </div>
          </div>

          {multiAttMode === 'single' && (
            <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
              <div>
                <label htmlFor="multi-att-date" className="block text-[11px] font-semibold text-slate-600 mb-1">
                  Tanggal Pertemuan
                </label>
                <input
                  id="multi-att-date"
                  type="date"
                  value={multiAttDate}
                  onChange={(e) => setMultiAttDate(e.target.value)}
                  className="w-full px-3 py-2 text-xs sm:text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                />
              </div>
              <div>
                <label htmlFor="multi-att-jam" className="block text-[11px] font-semibold text-slate-600 mb-1">
                  Jam Ke-
                </label>
                <JamKeSelect
                  id="multi-att-jam"
                  value={multiAttJamKe}
                  onChange={setMultiAttJamKe}
                  extraOptions={journals.map((j) => j.jamKe)}
                />
              </div>
              <div>
                <label htmlFor="multi-att-topic" className="block text-[11px] font-semibold text-slate-600 mb-1">
                  Materi Pokok (Opsional)
                </label>
                <input
                  id="multi-att-topic"
                  type="text"
                  value={multiAttTopic}
                  onChange={(e) => setMultiAttTopic(e.target.value)}
                  placeholder="Default: Pertemuan KBM"
                  className="w-full px-3 py-2 text-xs sm:text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                />
              </div>
            </div>
          )}

          <div className="p-3 rounded-xl bg-slate-50 border border-slate-200 space-y-2">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <span className="text-xs font-semibold text-slate-700">
                Kelas yang Diikutsertakan ({multiAttActiveSelectedClasses.length}/
                {multiAttEditableClasses.length})
              </span>
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  onClick={() => setMultiAttSelectedClasses(multiAttEditableClasses)}
                  className="text-[11px] font-semibold text-indigo-700 hover:underline"
                >
                  Pilih Semua
                </button>
                <span className="text-slate-300">·</span>
                <button
                  type="button"
                  onClick={() => setMultiAttSelectedClasses([])}
                  className="text-[11px] font-semibold text-slate-600 hover:underline"
                >
                  Kosongkan
                </button>
              </div>
            </div>

            {multiAttEditableClasses.length === 0 ? (
              <p className="text-xs text-amber-700">
                Tidak ada kelas yang dapat diisi untuk mata pelajaran yang dipilih.
              </p>
            ) : (
              <div className="flex flex-wrap gap-1.5 max-h-36 overflow-y-auto py-0.5">
                {multiAttEditableClasses.map((cls) => {
                  const checked = multiAttActiveSelectedClasses.includes(cls);
                  const studentCount = (studentsByClassMap.get(cls) || []).length;
                  return (
                    <button
                      key={cls}
                      type="button"
                      onClick={() => toggleMultiAttClass(cls)}
                      className={`px-2.5 py-1 rounded-lg border text-xs font-semibold transition-colors inline-flex items-center gap-1.5 ${
                        checked
                          ? 'bg-indigo-600 border-indigo-600 text-white'
                          : 'bg-white border-slate-200 text-slate-700 hover:bg-slate-100'
                      }`}
                    >
                      <span>{cls}</span>
                      <span className={`text-[10px] tabular-nums ${checked ? 'text-white/85' : 'text-slate-400'}`}>
                        ({studentCount})
                      </span>
                    </button>
                  );
                })}
              </div>
            )}
          </div>

          <div className="flex flex-wrap items-center justify-between gap-2">
            <button
              type="button"
              onClick={handleDownloadMultiAttTemplate}
              disabled={!multiAttSubject || multiAttActiveSelectedClasses.length === 0}
              className="app-pressable min-h-[42px] sm:min-h-0 px-3.5 py-2 rounded-lg border border-emerald-200 bg-emerald-50 hover:bg-emerald-100 text-xs font-semibold text-emerald-800 inline-flex items-center gap-1.5 whitespace-nowrap disabled:opacity-50"
            >
              <FileSpreadsheet className="w-4 h-4 text-emerald-600" />
              Unduh Template {multiAttActiveSelectedClasses.length} Kelas (.xlsx)
            </button>

            <div>
              <input
                ref={multiAttFileInputRef}
                type="file"
                accept=".xlsx,.xls,.csv"
                onChange={handleMultiAttImportFile}
                className="hidden"
                id="multi-att-file-upload"
              />
              <label
                htmlFor="multi-att-file-upload"
                className="app-pressable min-h-[42px] sm:min-h-0 cursor-pointer px-3.5 py-2 rounded-lg border border-indigo-200 bg-indigo-50 hover:bg-indigo-100 text-xs font-semibold text-indigo-700 inline-flex items-center gap-1.5 whitespace-nowrap"
              >
                <Upload className="w-4 h-4" />
                Unggah Excel / CSV
              </label>
            </div>
          </div>

          <div className="space-y-1.5">
            <p className="text-xs text-slate-600">
              Atau tempel langsung baris lintas kelas dari Excel (kolom:{' '}
              <strong>
                {multiAttMode === 'ledger'
                  ? 'Kelas, NIS, Nama Siswa, Tanggal 1, Tanggal 2'
                  : 'Kelas, NIS, Nama Siswa (opsional), Status (H/S/I/A/D), Keterangan'}
              </strong>
              ):
            </p>
            <textarea
              rows={4}
              value={multiAttPasteText}
              onChange={(e) => setMultiAttPasteText(e.target.value)}
              placeholder={
                multiAttMode === 'ledger'
                  ? 'Kelas\tNIS\tNama Siswa\t2026-12-13\t2026-12-14\nX-A\t25001\tAhmad\tH\tS\nX-B\t25037\tBudi\tH\tI'
                  : 'X-A\t25001\tS\tDemam\nX-B\t25037\tI\tAcara keluarga'
              }
              className="w-full px-3 py-2 text-xs font-mono-tabular border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600"
            />
          </div>

          <div className="flex flex-col-reverse sm:flex-row sm:justify-end gap-2 pt-2 border-t border-slate-100">
            <button
              type="button"
              onClick={() => setMultiAttImportOpen(false)}
              className="app-pressable min-h-[44px] sm:min-h-0 px-4 py-2 rounded-lg border border-slate-200 text-sm font-medium text-slate-700 hover:bg-slate-50 w-full sm:w-auto justify-center"
            >
              Tutup
            </button>
            <button
              type="button"
              onClick={() => {
                const rows = splitAttendancePasteText(multiAttPasteText);
                if (rows.length === 0) {
                  onToast('error', 'Tempelkan baris data lintas kelas terlebih dahulu atau unggah file Excel.');
                  return;
                }
                applyMultiClassAttendanceSheets(
                  [{ sheetName: 'Tempel', rows }],
                  'teks tempel'
                );
              }}
              disabled={!multiAttSubject || multiAttEditableClasses.length === 0}
              className="app-pressable min-h-[44px] sm:min-h-0 px-4 py-2 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white text-sm font-semibold transition-colors inline-flex items-center justify-center gap-1.5 whitespace-nowrap w-full sm:w-auto disabled:opacity-50"
            >
              <Plus className="w-4 h-4" />
              Terapkan Impor Banyak Kelas
            </button>
          </div>
        </div>
      </FormModal>

      <FormModal
        open={moveClassOpen}
        title="Pindah / Salin Kelas Kehadiran & Jurnal"
        subtitle={`TA ${session.academicYear} · Semester ${session.semester} — Koreksi data kehadiran yang terlanjur tersimpan di kelas lain`}
        maxWidthClass="max-w-2xl"
        onClose={() => setMoveClassOpen(false)}
      >
        <div className="p-4 sm:p-5 space-y-4">
          {ledgerDirty && (
            <div className="px-3 py-2.5 rounded-lg bg-amber-50 border border-amber-200 text-xs text-amber-900">
              Ada perubahan leger kehadiran yang belum disimpan. Simpan terlebih dahulu jika ingin ikut dipindahkan, atau proses ini hanya memindahkan data yang sudah tersimpan.
            </div>
          )}

          {moveSourceClassOptions.length === 0 || moveTargetClassOptions.length === 0 ? (
            <div className="p-4 rounded-xl bg-slate-50 border border-slate-200 text-xs sm:text-sm text-slate-700 space-y-1">
              <p className="font-semibold text-slate-900">
                Belum tersedia kelas asal/tujuan untuk dipindahkan.
              </p>
              <p className="text-xs text-slate-600">
                Pastikan sudah ada minimal 1 pertemuan tersimpan pada periode aktif serta minimal 2 kelas yang berada di dalam lingkup penugasan Anda.
              </p>
            </div>
          ) : (
            <>
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                <div>
                  <label htmlFor="move-att-src" className="block text-[11px] font-semibold text-slate-600 mb-1">
                    Kelas Asal (Yang Salah Input)
                  </label>
                  <select
                    id="move-att-src"
                    value={moveSourceClass}
                    onChange={(e) => {
                      const nextSrc = e.target.value;
                      setMoveSourceClass(nextSrc);
                      setMoveSubjectFilter('ALL');
                      if (moveTargetClass === nextSrc) {
                        setMoveTargetClass(classOptions.find((c) => c !== nextSrc) || '');
                      }
                      setMoveSelectedJournalIds(
                        activeJournals
                          .filter((j) => areClassNamesEquivalent(j.className, nextSrc))
                          .map((j) => j.id)
                      );
                    }}
                    className="w-full px-3 py-2 text-xs sm:text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                  >
                    <option value="">--Pilih Kelas Asal--</option>
                    {moveSourceClassOptions.map((opt) => (
                      <option key={opt.name} value={opt.name}>
                        {opt.name} ({opt.count} pertemuan)
                      </option>
                    ))}
                  </select>
                </div>

                <div>
                  <label htmlFor="move-att-tgt" className="block text-[11px] font-semibold text-slate-600 mb-1">
                    Kelas Tujuan (Yang Benar)
                  </label>
                  <select
                    id="move-att-tgt"
                    value={moveTargetClass}
                    onChange={(e) => setMoveTargetClass(e.target.value)}
                    className="w-full px-3 py-2 text-xs sm:text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                  >
                    <option value="">--Pilih Kelas Tujuan--</option>
                    {moveTargetClassOptions.map((c) => (
                      <option key={c} value={c}>
                        {c}
                      </option>
                    ))}
                  </select>
                </div>
              </div>

              {moveSubjectOptions.length > 1 && (
                <div>
                  <label htmlFor="move-att-subj" className="block text-[11px] font-semibold text-slate-600 mb-1">
                    Filter Mata Pelajaran di {moveSourceClass}
                  </label>
                  <select
                    id="move-att-subj"
                    value={moveSubjectFilter}
                    onChange={(e) => {
                      const nextSubj = e.target.value;
                      setMoveSubjectFilter(nextSubj);
                      setMoveSelectedJournalIds(
                        activeJournals
                          .filter(
                            (j) =>
                              areClassNamesEquivalent(j.className, moveSourceClass) &&
                              (nextSubj === 'ALL' || j.subject === nextSubj)
                          )
                          .map((j) => j.id)
                      );
                    }}
                    className="w-full px-3 py-2 text-xs sm:text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                  >
                    <option value="ALL">Semua Mata Pelajaran</option>
                    {moveSubjectOptions.map((s) => (
                      <option key={s} value={s}>
                        {s}
                      </option>
                    ))}
                  </select>
                </div>
              )}

              <div className="space-y-2">
                <span className="block text-[11px] font-semibold text-slate-600">
                  Pertemuan / Kehadiran yang Diproses
                </span>
                <div className="grid grid-cols-2 gap-1 p-1 rounded-lg bg-slate-100 border border-slate-200">
                  <button
                    type="button"
                    onClick={() => setMoveScopeMode('all')}
                    className={`px-2 py-1.5 rounded-md text-xs font-semibold transition-colors whitespace-nowrap ${
                      moveScopeMode === 'all'
                        ? 'bg-white text-indigo-700 shadow-xs'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    Semua Pertemuan ({moveSourceJournals.length})
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      setMoveScopeMode('selected');
                      if (moveSelectedJournalIds.length === 0) {
                        setMoveSelectedJournalIds(moveSourceJournals.map((j) => j.id));
                      }
                    }}
                    className={`px-2 py-1.5 rounded-md text-xs font-semibold transition-colors whitespace-nowrap ${
                      moveScopeMode === 'selected'
                        ? 'bg-white text-indigo-700 shadow-xs'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    Pilih Pertemuan Tertentu
                  </button>
                </div>

                {moveScopeMode === 'selected' && (
                  <div className="p-2.5 rounded-xl bg-slate-50 border border-slate-200 space-y-2">
                    <div className="flex items-center justify-between text-[11px]">
                      <span className="font-semibold text-slate-700">
                        Dipilih: {moveEffectiveTargetJournals.length}/{moveSourceJournals.length} pertemuan
                      </span>
                      <div className="flex items-center gap-2">
                        <button
                          type="button"
                          onClick={() => setMoveSelectedJournalIds(moveSourceJournals.map((j) => j.id))}
                          className="font-semibold text-indigo-700 hover:underline"
                        >
                          Pilih Semua
                        </button>
                        <span className="text-slate-300">·</span>
                        <button
                          type="button"
                          onClick={() => setMoveSelectedJournalIds([])}
                          className="font-semibold text-slate-600 hover:underline"
                        >
                          Kosongkan
                        </button>
                      </div>
                    </div>
                    <div className="max-h-40 overflow-y-auto divide-y divide-slate-200/70 bg-white rounded-lg border border-slate-200">
                      {moveSourceJournals.map((j) => {
                        const checked = moveSelectedJournalIds.includes(j.id);
                        const sum = summarizeJournalRow(j);
                        return (
                          <label
                            key={j.id}
                            className="flex items-start gap-2.5 px-3 py-2 text-xs cursor-pointer hover:bg-slate-50"
                          >
                            <input
                              type="checkbox"
                              checked={checked}
                              onChange={() =>
                                setMoveSelectedJournalIds((prev) =>
                                  prev.includes(j.id)
                                    ? prev.filter((id) => id !== j.id)
                                    : [...prev, j.id]
                                )
                              }
                              className="mt-0.5 rounded border-slate-300 text-indigo-600 focus:ring-indigo-600"
                            />
                            <div className="min-w-0 flex-1">
                              <div className="flex flex-wrap items-center gap-1.5">
                                <span className="font-bold text-slate-900 tabular-nums">
                                  {formatShortDateId(j.date)}
                                </span>
                                <span className="text-slate-500">Jam {j.jamKe}</span>
                                <span className="font-semibold text-indigo-700">{j.subject}</span>
                                <span
                                  className={`px-1.5 py-0.5 rounded text-[10px] font-semibold ${
                                    isPlannedJournal(j)
                                      ? 'bg-amber-100 text-amber-800'
                                      : 'bg-emerald-50 text-emerald-700'
                                  }`}
                                >
                                  {isPlannedJournal(j) ? 'Direncanakan' : 'Terlaksana'}
                                </span>
                              </div>
                              <p className="text-slate-600 truncate">
                                {j.topic} · H:{sum.counts.H} S:{sum.counts.S} I:{sum.counts.I} A:{sum.counts.A} D:{sum.counts.D}
                              </p>
                            </div>
                          </label>
                        );
                      })}
                    </div>
                  </div>
                )}
              </div>

              <div className="p-3 rounded-xl bg-slate-50 border border-slate-200 space-y-2">
                <span className="block text-xs font-semibold text-slate-700">
                  Pemetaan Kehadiran Siswa ke Kelas Tujuan
                </span>
                <label className="flex items-start gap-2 text-xs text-slate-700 cursor-pointer">
                  <input
                    type="radio"
                    name="move-att-mapping"
                    checked={moveAttendanceMapping === 'preserve_by_order'}
                    onChange={() => setMoveAttendanceMapping('preserve_by_order')}
                    className="mt-0.5 text-indigo-600 focus:ring-indigo-600"
                  />
                  <span>
                    <strong>Cocokkan No. Absen / Urutan Siswa</strong> — mempertahankan status S/I/A/D &amp; catatan berdasarkan nomor absen atau urutan siswa yang sama (siswa tambahan otomatis Hadir).
                  </span>
                </label>
                <label className="flex items-start gap-2 text-xs text-slate-700 cursor-pointer">
                  <input
                    type="radio"
                    name="move-att-mapping"
                    checked={moveAttendanceMapping === 'reset_present'}
                    onChange={() => setMoveAttendanceMapping('reset_present')}
                    className="mt-0.5 text-indigo-600 focus:ring-indigo-600"
                  />
                  <span>
                    <strong>Reset Semua Siswa Kelas Tujuan ke Hadir (H)</strong> — memindahkan tanggal, jam, mapel, dan materi ke kelas tujuan lalu menandai semua siswa kelas tujuan Hadir agar bisa dicek ulang.
                  </span>
                </label>
              </div>

              <div className="space-y-2 pt-1">
                <label className="flex items-start gap-2 text-xs text-slate-700 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={moveOverwriteExisting}
                    onChange={(e) => setMoveOverwriteExisting(e.target.checked)}
                    className="mt-0.5 rounded border-slate-300 text-indigo-600 focus:ring-indigo-600"
                  />
                  <span>
                    Timpa jika di kelas tujuan sudah ada pertemuan di tanggal, jam, &amp; mapel yang sama
                  </span>
                </label>
                <label className="flex items-start gap-2 text-xs text-slate-700 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={moveDeleteSource}
                    onChange={(e) => setMoveDeleteSource(e.target.checked)}
                    className="mt-0.5 rounded border-slate-300 text-indigo-600 focus:ring-indigo-600"
                  />
                  <span>
                    Hapus pertemuan dari kelas asal setelah dipindahkan (<strong>Pindah</strong> — kosongkan centang jika hanya ingin <strong>Menyalin</strong>)
                  </span>
                </label>
              </div>

              <div
                className={`px-3.5 py-2.5 rounded-xl border text-xs ${
                  movePreviewStats.ready > 0
                    ? 'bg-emerald-50/70 border-emerald-200 text-emerald-900'
                    : 'bg-amber-50 border-amber-200 text-amber-900'
                }`}
              >
                <div className="flex flex-wrap items-center justify-between gap-2 font-semibold">
                  <span>
                    Ringkasan: {movePreviewStats.ready} pertemuan siap {moveDeleteSource ? 'dipindahkan' : 'disalin'}
                  </span>
                  {movePreviewStats.conflicts > 0 && (
                    <span className="text-amber-700">
                      {moveOverwriteExisting
                        ? `${movePreviewStats.conflicts} bentrok akan ditimpa`
                        : `${movePreviewStats.conflicts} bentrok akan dilewati`}
                    </span>
                  )}
                </div>
                {movePreviewStats.forbidden > 0 && (
                  <p className="text-[11px] text-rose-700 mt-1">
                    {movePreviewStats.forbidden} pertemuan tidak memiliki akses tulis di kelas {moveTargetClass} sehingga akan dilewati.
                  </p>
                )}
              </div>
            </>
          )}

          <div className="flex flex-col-reverse sm:flex-row sm:justify-end gap-2 pt-2 border-t border-slate-100">
            <button
              type="button"
              onClick={() => setMoveClassOpen(false)}
              className="app-pressable min-h-[44px] sm:min-h-0 px-4 py-2 rounded-lg border border-slate-200 text-sm font-medium text-slate-700 hover:bg-slate-50 w-full sm:w-auto justify-center"
            >
              Tutup
            </button>
            {moveSourceClassOptions.length > 0 && moveTargetClassOptions.length > 0 && (
              <button
                type="button"
                onClick={handleExecuteMoveClass}
                disabled={movePreviewStats.ready === 0}
                className="app-pressable min-h-[44px] sm:min-h-0 px-4 py-2 rounded-lg bg-amber-600 hover:bg-amber-700 text-white text-sm font-semibold transition-colors inline-flex items-center justify-center gap-1.5 whitespace-nowrap w-full sm:w-auto disabled:opacity-50"
              >
                <ArrowRightLeft className="w-4 h-4" />
                {moveDeleteSource ? 'Pindahkan Sekarang' : 'Salin Sekarang'}
              </button>
            )}
          </div>
        </div>
      </FormModal>

      <StudentDetailModal
        student={detailStudent}
        db={db}
        onClose={() => setDetailStudent(null)}
      />
    </div>
  );
}
