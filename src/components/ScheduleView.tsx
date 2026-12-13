import React, { useEffect, useMemo, useRef, useState } from 'react';
import * as XLSX from 'xlsx';
import {
  AlertTriangle,
  CalendarClock,
  ClipboardPlus,
  Copy,
  LayoutGrid,
  Pencil,
  Plus,
  Search,
  Trash2,
  Upload,
} from 'lucide-react';
import { DayOfWeek, PortalDatabase, SemesterType, SystemSettings, TeachingSchedule } from '../types';
import {
  exportDatasetToPdf,
  exportDatasetToWordDoc,
  exportRowsToXls,
  exportRowsToXlsx,
  printDatasetExact,
} from '../utils/exportHelpers';
import {
  compareClassNames,
  detectScheduleConflicts,
  formatTeacherAssignmentsSummary,
  getPeriodTimeLabelMap,
  getSpecialClassMemberIds,
  getTeacherSubjects,
  getTodayISO,
  isNonTeachingSubjectLabel,
  isSpecialClass,
  resolveSchoolTimeRange,
  resolveSubjectsForClassAndTeacher,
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
import { ScheduleMatrixView } from './ScheduleMatrixView';
import { TableExportToolbar } from './TableExportToolbar';

interface ScheduleFormDraft {
  open: boolean;
  editingId: string | null;
  editingPeriod: { academicYear: string; semester: SemesterType } | null;
  day: DayOfWeek | '';
  jamKe: string;
  timeRange: string;
  className: string;
  subject: string;
  teacherName: string;
  room: string;
  notes: string;
}

interface ScheduleViewProps {
  db: PortalDatabase;
  onUpsertSchedule: (item: TeachingSchedule) => void;
  onImportSchedulesBatch: (incoming: Omit<TeachingSchedule, 'id'>[]) => number;
  onDeleteSchedule: (id: string) => void;
  onDeleteSchedules: (ids: string[]) => void;
  onUpdateSettings?: (updater: (prev: SystemSettings) => SystemSettings) => void;
  onCreateJournalFromSchedule: (item: TeachingSchedule) => void;
  onToast: (type: 'success' | 'error' | 'info', message: string) => void;
  onConfirm: (cfg: Omit<ConfirmDialogState, 'open'>) => void;
}

const DAYS_OF_WEEK: DayOfWeek[] = ['Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu'];
const SCHEDULE_HEADERS = ['Hari', 'Jam Ke', 'Waktu', 'Kelas', 'Mata Pelajaran', 'Guru Pengampu', 'Ruang', 'Keterangan'];

export function ScheduleView({
  db,
  onUpsertSchedule,
  onImportSchedulesBatch,
  onDeleteSchedule,
  onDeleteSchedules,
  onUpdateSettings,
  onCreateJournalFromSchedule,
  onToast,
  onConfirm,
}: ScheduleViewProps) {
  const { schedules, teachers, students, settings, session } = db;
  const roleScope = useMemo(() => resolveUserRoleScope(db), [db]);
  const { caps } = roleScope;

  const classOptions = useMemo(() => {
    if (roleScope.allowedClasses !== null) {
      return roleScope.allowedClasses;
    }
    const set = new Set(settings.masterClasses);
    Object.keys(settings.specialClassMemberships || {}).forEach((cls) => {
      if (cls) set.add(cls);
    });
    students.forEach((s) => {
      if (s.className) set.add(s.className);
    });
    return Array.from(set).sort(compareClassNames);
  }, [roleScope.allowedClasses, settings.masterClasses, settings.specialClassMemberships, students]);

  const subjectOptions = useMemo(() => {
    if (caps.isGuruMapel && roleScope.allowedSubjects !== null) {
      return roleScope.allowedSubjects;
    }
    const set = new Set(settings.masterSubjects);
    teachers.forEach((t) => {
      getTeacherSubjects(t).forEach((subj) => set.add(subj));
    });
    return Array.from(set);
  }, [caps.isGuruMapel, roleScope.allowedSubjects, settings.masterSubjects, teachers]);

  const teacherOptions = useMemo(() => {
    if (!caps.isAdmin && !caps.isPrincipal && roleScope.matchedTeacher) {
      return [roleScope.matchedTeacher.name];
    }
    const set = new Set<string>();
    if (settings.teacherName) set.add(settings.teacherName);
    teachers.forEach((t) => {
      if (t.name) set.add(t.name);
    });
    return Array.from(set);
  }, [caps.isAdmin, caps.isPrincipal, roleScope.matchedTeacher, teachers, settings.teacherName]);

  // Form state
  const [editingId, setEditingId] = useState<string | null>(null);
  const [editingPeriod, setEditingPeriod] = useState<{
    academicYear: string;
    semester: SemesterType;
  } | null>(null);
  const [day, setDay] = useState<DayOfWeek | ''>('');
  const [jamKe, setJamKe] = useState('1-2');
  const [timeRange, setTimeRange] = useState('07:00 - 08:30');
  const [className, setClassName] = useState('');
  const [subject, setSubject] = useState('');
  const [teacherName, setTeacherName] = useState(
    caps.isGuruMapel
      ? roleScope.matchedTeacher?.name || session.userName || ''
      : teacherOptions[0] || ''
  );
  const [room, setRoom] = useState('');
  const [notes, setNotes] = useState('');
  const [timeManuallyEdited, setTimeManuallyEdited] = useState(false);

  const periodTimeLabels = useMemo(
    () => getPeriodTimeLabelMap(day, settings.lessonPeriodSlots),
    [day, settings.lessonPeriodSlots]
  );

  const resolvedSchoolTime = useMemo(
    () => resolveSchoolTimeRange(jamKe, day, settings.lessonPeriodSlots),
    [jamKe, day, settings.lessonPeriodSlots]
  );

  const matchedFormTeacher = useMemo(
    () =>
      teachers.find(
        (t) => t.name.trim().toLowerCase() === teacherName.trim().toLowerCase()
      ) ?? null,
    [teachers, teacherName]
  );

  // Import state
  const [pasteText, setPasteText] = useState('');
  const fileInputRef = useRef<HTMLInputElement | null>(null);

  // Filter & Selection state
  const [filterDay, setFilterDay] = useState<string>('');
  const [filterClass, setFilterClass] = useState<string>('');
  const [searchQuery, setSearchQuery] = useState('');
  const [selectedIds, setSelectedIds] = useState<Set<string>>(new Set());
  const [viewMode, setViewMode] = useState<'list' | 'matrix'>('list');
  const [formModalOpen, setFormModalOpen] = useState(false);
  const [importModalOpen, setImportModalOpen] = useState(false);

  const draftStorageKey = useMemo(
    () =>
      buildFormDraftKey(
        'schedule',
        session.email || session.accountId || session.userName,
        session.academicYear,
        session.semester
      ),
    [session.email, session.accountId, session.userName, session.academicYear, session.semester]
  );

  useEffect(() => {
    if (!caps.canManageSchedules) return;
    const saved = readFormDraft<ScheduleFormDraft>(draftStorageKey);
    if (!saved || !saved.open) return;
    setEditingId(typeof saved.editingId === 'string' ? saved.editingId : null);
    setEditingPeriod(
      saved.editingPeriod &&
        typeof saved.editingPeriod.academicYear === 'string' &&
        (saved.editingPeriod.semester === 'Ganjil' || saved.editingPeriod.semester === 'Genap')
        ? saved.editingPeriod
        : null
    );
    if (typeof saved.day === 'string') setDay(saved.day);
    if (typeof saved.jamKe === 'string') setJamKe(saved.jamKe);
    if (typeof saved.timeRange === 'string') setTimeRange(saved.timeRange);
    if (typeof saved.className === 'string') setClassName(saved.className);
    if (typeof saved.subject === 'string') setSubject(saved.subject);
    if (typeof saved.teacherName === 'string') setTeacherName(saved.teacherName);
    if (typeof saved.room === 'string') setRoom(saved.room);
    if (typeof saved.notes === 'string') setNotes(saved.notes);
    setFormModalOpen(true);
  }, [draftStorageKey, caps.canManageSchedules]);

  useEffect(() => {
    if (!formModalOpen) return;
    writeFormDraft<ScheduleFormDraft>(draftStorageKey, {
      open: true,
      editingId,
      editingPeriod,
      day,
      jamKe,
      timeRange,
      className,
      subject,
      teacherName,
      room,
      notes,
    });
  }, [
    formModalOpen,
    draftStorageKey,
    editingId,
    editingPeriod,
    day,
    jamKe,
    timeRange,
    className,
    subject,
    teacherName,
    room,
    notes,
  ]);

  useEffect(() => {
    setSelectedIds(new Set());
  }, [session.academicYear, session.semester]);

  const resolveScheduleSubjectFor = (
    cls: string,
    tName: string,
    currentSubject: string
  ): string => {
    if (!cls) return subjectOptions.length === 1 ? subjectOptions[0] : currentSubject;
    const matchedTeacher =
      teachers.find((t) => t.name.trim().toLowerCase() === tName.trim().toLowerCase()) ??
      roleScope.matchedTeacher;
    const { matchedSubjects, autoSubject } = resolveSubjectsForClassAndTeacher({
      className: cls,
      teachers,
      activeTeacher: matchedTeacher,
      schedules,
      academicYear: session.academicYear,
      semester: session.semester,
      teacherNames: tName.trim() ? [tName.trim()] : [],
      availableSubjects: subjectOptions,
      isGuruBk: caps.isGuruBk,
    });
    if (autoSubject) return autoSubject;
    if (matchedSubjects.length > 1) return '';
    return subjectOptions.length === 1 ? subjectOptions[0] : currentSubject;
  };

  const resetForm = () => {
    setEditingId(null);
    setEditingPeriod(null);
    setDay('');
    setJamKe('1-2');
    setTimeRange(
      resolveSchoolTimeRange('1-2', '', settings.lessonPeriodSlots) || '07:00 - 08:30'
    );
    setTimeManuallyEdited(false);
    const initialClass = classOptions.length === 1 ? classOptions[0] : '';
    const initialTeacher = caps.isGuruMapel
      ? roleScope.matchedTeacher?.name || session.userName || teacherOptions[0] || ''
      : teacherOptions[0] || '';
    setClassName(initialClass);
    setTeacherName(initialTeacher);
    setSubject(resolveScheduleSubjectFor(initialClass, initialTeacher, ''));
    setRoom('');
    setNotes('');
  };

  const formConflicts = useMemo(() => {
    const existingItem = editingId ? schedules.find((s) => s.id === editingId) : undefined;
    const targetYear =
      (editingId && (editingPeriod?.academicYear || existingItem?.academicYear)) ||
      session.academicYear;
    const targetSemester =
      (editingId && (editingPeriod?.semester || existingItem?.semester)) || session.semester;
    return detectScheduleConflicts({
      schedules,
      candidate: {
        id: editingId,
        day,
        jamKe,
        className,
        teacherName,
        academicYear: targetYear,
        semester: targetSemester,
      },
    });
  }, [
    schedules,
    editingId,
    editingPeriod,
    day,
    jamKe,
    className,
    teacherName,
    session.academicYear,
    session.semester,
  ]);

  const commitScheduleSave = (candidateItem: TeachingSchedule) => {
    onUpsertSchedule(candidateItem);
    onToast(
      'success',
      editingId ? 'Jadwal mengajar berhasil diperbarui.' : 'Jadwal mengajar baru ditambahkan.'
    );
    clearFormDraft(draftStorageKey);
    resetForm();
    setFormModalOpen(false);
  };

  const handleSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    if (!caps.canManageSchedules) {
      onToast('error', 'Peran Anda tidak memiliki izin mengelola jadwal.');
      return;
    }
    if (!day || !className || !subject || !teacherName.trim() || !jamKe.trim()) {
      onToast('error', 'Hari, Jam Ke, Kelas, Mata Pelajaran, dan Guru Pengampu wajib diisi.');
      return;
    }
    const existingItem = editingId ? schedules.find((s) => s.id === editingId) : undefined;
    const candidateItem: TeachingSchedule = {
      id: editingId ?? `sch-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
      day,
      jamKe: jamKe.trim(),
      timeRange: timeRange.trim() || resolvedSchoolTime || '-',
      className,
      subject,
      teacherName: teacherName.trim(),
      room: room.trim() || `Ruang ${className}`,
      academicYear:
        (editingId && (editingPeriod?.academicYear || existingItem?.academicYear)) ||
        session.academicYear,
      semester:
        (editingId && (editingPeriod?.semester || existingItem?.semester)) ||
        session.semester,
      notes: notes.trim(),
    };
    if (!caps.isAdmin && !roleScope.isOwnSchedule(candidateItem)) {
      onToast(
        'error',
        'Anda hanya dapat menyimpan jadwal mengajar milik Anda sendiri sesuai penugasan kelas dan mapel.'
      );
      return;
    }
    if (existingItem && !caps.isAdmin && !roleScope.isOwnSchedule(existingItem)) {
      onToast('error', 'Anda tidak memiliki izin mengubah jadwal milik guru lain.');
      return;
    }

    if (formConflicts.length > 0) {
      const detailLines = formConflicts
        .slice(0, 3)
        .map((c) => {
          const scopeLabel =
            c.conflictType === 'both'
              ? 'Guru & Kelas sama'
              : c.conflictType === 'teacher'
              ? 'Guru sama'
              : 'Kelas sama';
          return `${scopeLabel}: ${c.existingSchedule.day} Jam ${c.overlappingPeriods.join(', ')} (${c.existingSchedule.className} · ${c.existingSchedule.subject} · ${c.existingSchedule.teacherName})`;
        })
        .join('; ');
      onConfirm({
        title: 'Terdeteksi Bentrok Jadwal Mengajar',
        description: `Jadwal ini bertumpuk dengan jadwal yang sudah ada — ${detailLines}. Tetap simpan jadwal ini?`,
        confirmLabel: 'Tetap Simpan Jadwal',
        danger: true,
        onConfirm: () => commitScheduleSave(candidateItem),
      });
      return;
    }

    commitScheduleSave(candidateItem);
  };

  const handleEdit = (item: TeachingSchedule) => {
    if (!caps.canManageSchedules || (!caps.isAdmin && !roleScope.isOwnSchedule(item))) {
      onToast('error', 'Anda tidak memiliki izin mengedit jadwal ini.');
      return;
    }
    setEditingId(item.id);
    setEditingPeriod({ academicYear: item.academicYear, semester: item.semester });
    setDay(item.day);
    setJamKe(item.jamKe);
    setTimeRange(item.timeRange);
    const autoForEdit = resolveSchoolTimeRange(item.jamKe, item.day, settings.lessonPeriodSlots);
    setTimeManuallyEdited(Boolean(item.timeRange && autoForEdit && item.timeRange !== autoForEdit));
    setClassName(item.className);
    setSubject(item.subject);
    setTeacherName(item.teacherName);
    setRoom(item.room);
    setNotes(item.notes);
    setFormModalOpen(true);
  };

  const handleDelete = (item: TeachingSchedule) => {
    if (!caps.canManageSchedules || (!caps.isAdmin && !roleScope.isOwnSchedule(item))) {
      onToast('error', 'Anda tidak memiliki izin menghapus jadwal ini.');
      return;
    }
    onConfirm({
      title: 'Hapus Jadwal Mengajar',
      description: `Hapus jadwal ${item.day} (${item.jamKe}) kelas ${item.className} — ${item.subject}?`,
      confirmLabel: 'Hapus Jadwal',
      danger: true,
      onConfirm: () => {
        onDeleteSchedule(item.id);
        setSelectedIds((prev) => {
          const next = new Set(prev);
          next.delete(item.id);
          return next;
        });
        onToast('success', 'Jadwal berhasil dihapus.');
      },
    });
  };

  const periodScheduleCount = useMemo(
    () =>
      schedules.filter(
        (s) =>
          s.academicYear === session.academicYear &&
          s.semester === session.semester &&
          (caps.isAdmin || roleScope.isOwnSchedule(s))
      ).length,
    [schedules, session.academicYear, session.semester, caps.isAdmin, roleScope]
  );

  const latestOtherPeriodSchedules = useMemo(() => {
    if (periodScheduleCount > 0) return null;
    const grouped = new Map<string, { academicYear: string; semester: SemesterType; items: TeachingSchedule[] }>();
    schedules.forEach((s) => {
      if (s.academicYear === session.academicYear && s.semester === session.semester) return;
      if (!caps.isAdmin && !roleScope.isOwnSchedule(s)) return;
      const key = `${s.academicYear}__${s.semester}`;
      const cur = grouped.get(key) || {
        academicYear: s.academicYear,
        semester: s.semester,
        items: [],
      };
      cur.items.push(s);
      grouped.set(key, cur);
    });
    const candidates = Array.from(grouped.values()).sort((a, b) => {
      const yCmp = b.academicYear.localeCompare(a.academicYear);
      if (yCmp !== 0) return yCmp;
      if (a.semester === b.semester) return 0;
      return a.semester === 'Genap' ? -1 : 1;
    });
    return candidates[0] || null;
  }, [schedules, periodScheduleCount, session.academicYear, session.semester, caps.isAdmin, roleScope]);

  const handleCopyFromPreviousPeriod = () => {
    if (!caps.canManageSchedules || !latestOtherPeriodSchedules) return;
    const { academicYear: srcYear, semester: srcSem, items } = latestOtherPeriodSchedules;
    const allowedItems = caps.isAdmin ? items : items.filter((s) => roleScope.isOwnSchedule(s));
    if (allowedItems.length === 0) {
      onToast('error', 'Tidak ada jadwal sesuai lingkup Anda untuk disalin.');
      return;
    }
    onConfirm({
      title: 'Salin Jadwal dari Periode Sebelumnya?',
      description: `Salin ${allowedItems.length} jadwal mengajar dari TA ${srcYear} (${srcSem}) ke TA ${session.academicYear} (${session.semester})? Jadwal di periode lama tetap tersimpan aman.`,
      confirmLabel: `Salin ${allowedItems.length} Jadwal`,
      onConfirm: () => {
        const payload: Omit<TeachingSchedule, 'id'>[] = allowedItems.map(({ id: _id, ...rest }) => ({
          ...rest,
          academicYear: session.academicYear,
          semester: session.semester,
        }));
        const count = onImportSchedulesBatch(payload);
        onToast(
          'success',
          `${count} jadwal berhasil disalin ke TA ${session.academicYear} (${session.semester}).`
        );
      },
    });
  };

  const periodOwnSchedules = useMemo(
    () =>
      schedules.filter(
        (s) =>
          s.academicYear === session.academicYear &&
          s.semester === session.semester &&
          roleScope.isOwnSchedule(s)
      ),
    [schedules, session.academicYear, session.semester, roleScope]
  );

  const conflictLabelByScheduleId = useMemo(() => {
    const map = new Map<string, string>();
    const periodAll = schedules.filter(
      (s) => s.academicYear === session.academicYear && s.semester === session.semester
    );
    periodOwnSchedules.forEach((item) => {
      const conflicts = detectScheduleConflicts({
        schedules: periodAll,
        candidate: {
          id: item.id,
          day: item.day,
          jamKe: item.jamKe,
          className: item.className,
          teacherName: item.teacherName,
          academicYear: item.academicYear,
          semester: item.semester,
        },
      });
      if (conflicts.length > 0) {
        const first = conflicts[0];
        const scope =
          first.conflictType === 'both'
            ? 'Guru & Kelas'
            : first.conflictType === 'teacher'
            ? 'Bentrok Guru'
            : 'Bentrok Kelas';
        map.set(
          item.id,
          `${scope} · Jam ${first.overlappingPeriods.join(', ')} (${first.existingSchedule.className} · ${first.existingSchedule.subject})`
        );
      }
    });
    return map;
  }, [schedules, periodOwnSchedules, session.academicYear, session.semester]);

  const activeSchedules = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return periodOwnSchedules
      .filter((s) => {
        if (filterDay && filterDay !== 'ALL' && s.day !== filterDay) return false;
        if (filterClass && filterClass !== 'ALL' && s.className !== filterClass) return false;
        if (q) {
          return (
            s.subject.toLowerCase().includes(q) ||
            s.teacherName.toLowerCase().includes(q) ||
            s.className.toLowerCase().includes(q) ||
            s.room.toLowerCase().includes(q)
          );
        }
        return true;
      })
      .sort((a, b) => {
        const dDiff = DAYS_OF_WEEK.indexOf(a.day) - DAYS_OF_WEEK.indexOf(b.day);
        if (dDiff !== 0) return dDiff;
        return a.jamKe.localeCompare(b.jamKe);
      });
  }, [periodOwnSchedules, filterDay, filterClass, searchQuery]);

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
      activeSchedules.length > 0 &&
      activeSchedules.every((s) => selectedIds.has(s.id))
    ) {
      setSelectedIds(new Set());
    } else {
      setSelectedIds(new Set(activeSchedules.map((s) => s.id)));
    }
  };

  const handleBulkDelete = () => {
    if (!caps.canManageSchedules || selectedIds.size === 0) return;
    const deletableIds = activeSchedules
      .filter((s) => selectedIds.has(s.id) && (caps.isAdmin || roleScope.isOwnSchedule(s)))
      .map((s) => s.id);
    if (deletableIds.length === 0) {
      onToast('error', 'Tidak ada jadwal terpilih yang dapat Anda hapus.');
      return;
    }
    const count = deletableIds.length;
    onConfirm({
      title: 'Hapus Jadwal Terpilih',
      description: `Hapus ${count} jadwal mengajar yang dipilih?`,
      confirmLabel: `Hapus ${count} Jadwal`,
      danger: true,
      onConfirm: () => {
        onDeleteSchedules(deletableIds);
        setSelectedIds(new Set());
        onToast('success', `${count} jadwal mengajar berhasil dihapus.`);
      },
    });
  };

  const exportSource = useMemo(() => {
    if (selectedIds.size > 0) {
      const chosen = activeSchedules.filter((s) => selectedIds.has(s.id));
      if (chosen.length > 0) return chosen;
    }
    return activeSchedules;
  }, [activeSchedules, selectedIds]);

  const buildScheduleMatrix = () => {
    const headers = ['No', ...SCHEDULE_HEADERS];
    const rows = exportSource.map((s, idx) => [
      idx + 1,
      s.day,
      s.jamKe,
      s.timeRange,
      s.className,
      s.subject,
      s.teacherName,
      s.room,
      s.notes || '-',
    ]);
    return { headers, rows };
  };

  const handleDownloadTemplate = () => {
    exportRowsToXlsx(
      'Template Jadwal',
      SCHEDULE_HEADERS,
      [
        [
          'Senin',
          '1-2',
          '07:00 - 08:30',
          classOptions[0] || 'X-A',
          settings.masterSubjects[0] || 'Matematika',
          teacherOptions[0] || settings.teacherName,
          'Ruang X-A',
          'Pertemuan reguler',
        ],
      ],
      'Template_Jadwal_Mengajar_E-Guru.xlsx'
    );
    onToast('success', 'Template Excel (.xlsx) Jadwal Mengajar berhasil diunduh.');
  };

  const parseRowsToSchedules = (
    rawRows: string[][]
  ): { items: Omit<TeachingSchedule, 'id'>[]; skippedScopeCount: number } => {
    const result: Omit<TeachingSchedule, 'id'>[] = [];
    let skippedScopeCount = 0;
    const ownTeacherFallback =
      roleScope.matchedTeacher?.name || session.userName || settings.teacherName;

    rawRows.forEach((cols, index) => {
      if (cols.length < 4) return;
      const clean = (i: number) => String(cols[i] ?? '').trim();
      if (index === 0 && clean(0).toLowerCase() === 'hari') return;
      const rawDay = clean(0);
      const validDay: DayOfWeek = DAYS_OF_WEEK.includes(rawDay as DayOfWeek)
        ? (rawDay as DayOfWeek)
        : 'Senin';
      const cls = clean(3);
      const subj = clean(4);
      if (!cls || !subj) return;

      const candidate: Omit<TeachingSchedule, 'id'> = {
        day: validDay,
        jamKe: clean(1) || '1-2',
        timeRange: clean(2) || '-',
        className: cls,
        subject: subj,
        teacherName: !caps.isAdmin ? ownTeacherFallback : clean(5) || settings.teacherName,
        room: clean(6) || `Ruang ${cls}`,
        notes: clean(7),
        academicYear: session.academicYear,
        semester: session.semester,
      };
      if (!caps.isAdmin && !roleScope.isOwnSchedule({ id: 'import-preview', ...candidate })) {
        skippedScopeCount += 1;
        return;
      }
      result.push(candidate);
    });
    return { items: result, skippedScopeCount };
  };

  const handleImportPaste = () => {
    if (!caps.canManageSchedules) return;
    const lines = pasteText.split(/\r?\n/).map((l) => l.trim()).filter(Boolean);
    if (lines.length === 0) {
      onToast('error', 'Tempelkan baris jadwal terlebih dahulu.');
      return;
    }
    const matrix = lines.map((l) => (l.includes('\t') ? l.split('\t') : l.includes(';') ? l.split(';') : l.split(',')));
    const { items: parsed, skippedScopeCount } = parseRowsToSchedules(matrix);
    if (parsed.length === 0) {
      onToast(
        'error',
        skippedScopeCount > 0
          ? `${skippedScopeCount} baris jadwal berada di luar penugasan Anda.`
          : 'Format jadwal tidak valid.'
      );
      return;
    }
    onConfirm({
      title: 'Simpan Data Impor Jadwal?',
      description: `Ditemukan ${parsed.length} baris jadwal mengajar siap disimpan${
        skippedScopeCount > 0 ? ` (${skippedScopeCount} baris di luar lingkup Anda dilewati)` : ''
      }. Apakah Anda ingin menyimpan data impor ini sekarang?`,
      confirmLabel: 'Ya, Simpan Jadwal',
      onConfirm: () => {
        const count = onImportSchedulesBatch(parsed);
        setPasteText('');
        setImportModalOpen(false);
        onToast('success', `${count} jadwal mengajar berhasil diimpor.`);
      },
      onCancel: () => {
        onToast('info', 'Impor jadwal mengajar dibatalkan, data belum disimpan.');
      },
    });
  };

  const handleImportFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file || !caps.canManageSchedules) return;
    try {
      const buf = await file.arrayBuffer();
      const wb = XLSX.read(buf, { type: 'array' });
      const ws = wb.Sheets[wb.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json<string[]>(ws, { header: 1, defval: '' });
      const { items: parsed, skippedScopeCount } = parseRowsToSchedules(rows);
      if (parsed.length === 0) {
        onToast(
          'error',
          skippedScopeCount > 0
            ? `${skippedScopeCount} baris jadwal pada file berada di luar penugasan Anda.`
            : 'Tidak ditemukan baris jadwal yang valid.'
        );
        return;
      }
      onConfirm({
        title: 'Simpan Data Impor Jadwal?',
        description: `File "${file.name}" berisi ${parsed.length} jadwal mengajar valid${
          skippedScopeCount > 0 ? ` (${skippedScopeCount} baris di luar lingkup Anda dilewati)` : ''
        }. Apakah Anda ingin menyimpan data impor ini?`,
        confirmLabel: 'Ya, Simpan Jadwal',
        onConfirm: () => {
          const count = onImportSchedulesBatch(parsed);
          setImportModalOpen(false);
          onToast('success', `${count} jadwal berhasil diimpor dari "${file.name}".`);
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

  return (
    <div className="space-y-6">
      {roleScope.emptyScopeNotice && (
        <div className="rounded-xl border border-amber-200 bg-amber-50 px-4 py-3 text-xs sm:text-sm text-amber-900">
          <strong>Informasi Lingkup ({caps.role}):</strong> {roleScope.emptyScopeNotice}
        </div>
      )}

      {/* Horizontal Sub-Menu & Action Bar */}
      <nav
        aria-label="Sub-menu Jadwal Mengajar"
        className="bg-white border border-slate-200 rounded-xl p-1.5 flex flex-col sm:flex-row sm:flex-wrap sm:items-center sm:justify-between gap-2"
      >
        <div className="flex items-center gap-1.5 overflow-x-auto no-scrollbar pb-0.5 sm:pb-0">
          <button
            type="button"
            onClick={() => setViewMode('list')}
            className={`app-pressable px-3.5 py-2 min-h-[44px] sm:min-h-0 rounded-lg text-xs sm:text-sm font-semibold inline-flex items-center gap-2 whitespace-nowrap shrink-0 transition-colors ${
              viewMode === 'list'
                ? 'bg-indigo-600 text-white shadow-xs'
                : 'text-slate-700 hover:bg-slate-100'
            }`}
          >
            <CalendarClock className="w-4 h-4 shrink-0" />
            <span>
              {caps.isGuruMapel
                ? 'Jadwal Mengajar Saya'
                : caps.isWaliKelas
                ? 'Jadwal Kelas Perwalian'
                : caps.isGuruBk
                ? 'Jadwal Kelas Binaan'
                : 'Daftar Jadwal Mengajar'}
            </span>
            <span
              className={`px-1.5 py-0.5 rounded text-[11px] font-bold tabular-nums ${
                viewMode === 'list' ? 'bg-white/20 text-white' : 'bg-slate-200 text-slate-700'
              }`}
            >
              {activeSchedules.length}
            </span>
          </button>

          <button
            type="button"
            onClick={() => setViewMode('matrix')}
            className={`app-pressable px-3.5 py-2 min-h-[44px] sm:min-h-0 rounded-lg text-xs sm:text-sm font-semibold inline-flex items-center gap-2 whitespace-nowrap shrink-0 transition-colors ${
              viewMode === 'matrix'
                ? 'bg-indigo-600 text-white shadow-xs'
                : 'text-slate-700 hover:bg-slate-100'
            }`}
          >
            <LayoutGrid className={`w-4 h-4 shrink-0 ${viewMode === 'matrix' ? 'text-white' : 'text-indigo-600'}`} />
            <span>Matriks Mingguan &amp; Unduh</span>
          </button>

          {caps.canManageSchedules && latestOtherPeriodSchedules && (
            <button
              type="button"
              onClick={handleCopyFromPreviousPeriod}
              className="app-pressable px-3.5 py-2 min-h-[44px] sm:min-h-0 rounded-lg text-slate-700 hover:bg-slate-100 text-xs sm:text-sm font-semibold transition-colors inline-flex items-center gap-2 whitespace-nowrap shrink-0"
            >
              <Copy className="w-4 h-4 text-indigo-600 shrink-0" />
              <span>
                Salin dari TA {latestOtherPeriodSchedules.academicYear} ({latestOtherPeriodSchedules.semester})
              </span>
            </button>
          )}
          {caps.canManageSchedules && (
            <button
              type="button"
              onClick={() => setImportModalOpen(true)}
              className="app-pressable px-3.5 py-2 min-h-[44px] sm:min-h-0 rounded-lg text-slate-700 hover:bg-slate-100 text-xs sm:text-sm font-semibold transition-colors inline-flex items-center gap-2 whitespace-nowrap shrink-0"
            >
              <Upload className="w-4 h-4 text-indigo-600 shrink-0" />
              <span>Impor Jadwal</span>
            </button>
          )}
        </div>
        {caps.canManageSchedules ? (
          <button
            type="button"
            onClick={() => {
              resetForm();
              setFormModalOpen(true);
            }}
            className="app-pressable w-full sm:w-auto px-3.5 py-2 min-h-[44px] sm:min-h-0 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white text-xs sm:text-sm font-semibold transition-colors inline-flex items-center justify-center gap-1.5 whitespace-nowrap shrink-0 shadow-xs"
          >
            <Plus className="w-4 h-4 shrink-0" />
            <span>Tambah Jadwal Guru Mengajar</span>
          </button>
        ) : (
          <span className="px-3 py-1.5 rounded-lg bg-amber-50 border border-amber-200 text-amber-800 text-xs font-semibold whitespace-nowrap shrink-0 self-start sm:self-auto">
            Tampilan Baca-Saja ({caps.role})
          </span>
        )}
      </nav>

      {viewMode === 'matrix' ? (
        <ScheduleMatrixView
          db={db}
          periodSchedules={periodOwnSchedules}
          filteredSchedules={activeSchedules}
          roleScope={roleScope}
          caps={caps}
          onEditSchedule={handleEdit}
          onCreateJournalFromSchedule={onCreateJournalFromSchedule}
          onUpdateSettings={onUpdateSettings}
          onToast={onToast}
        />
      ) : (
      /* Tabel Daftar Jadwal Mengajar */
      <section className="bg-white border border-slate-200 rounded-xl overflow-hidden">
        <div className="px-4 sm:px-5 py-4 border-b border-slate-200 space-y-3">
          <div className="flex flex-col lg:flex-row lg:items-center lg:justify-between gap-4">
            <div>
              <h2 className="text-base font-bold text-slate-900">
                Daftar Jadwal Mengajar ({activeSchedules.length})
              </h2>
              <p className="text-xs text-slate-500">
                Pilih baris untuk hapus massal, ekspor XLSX/XLS/Word/PDF, atau cetak jadwal resmi
                {conflictLabelByScheduleId.size > 0
                  ? ` · ${conflictLabelByScheduleId.size} jadwal terdeteksi bentrok`
                  : ''}
              </p>
            </div>

            <div className="grid grid-cols-1 min-[430px]:grid-cols-2 sm:flex sm:flex-wrap items-end gap-2.5 w-full lg:w-auto">
              <div className="w-full sm:w-auto">
                <label htmlFor="sch-filter-day" className="block text-[11px] font-semibold text-slate-600 mb-1">
                  Hari
                </label>
                <select
                  id="sch-filter-day"
                  value={filterDay}
                  onChange={(e) => setFilterDay(e.target.value)}
                  aria-label="Filter hari"
                  className="w-full sm:w-auto px-3 py-2 text-xs sm:text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                >
                  <option value="">--Pilih Hari--</option>
                  <option value="ALL">Semua Hari</option>
                  {DAYS_OF_WEEK.map((d) => (
                    <option key={d} value={d}>
                      {d}
                    </option>
                  ))}
                </select>
              </div>

              <div className="w-full sm:w-auto">
                <label htmlFor="sch-filter-class" className="block text-[11px] font-semibold text-slate-600 mb-1">
                  Kelas
                </label>
                <select
                  id="sch-filter-class"
                  value={filterClass}
                  onChange={(e) => setFilterClass(e.target.value)}
                  aria-label="Filter kelas"
                  className="w-full sm:w-auto px-3 py-2 text-xs sm:text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                >
                  <option value="">--Pilih Kelas--</option>
                  <option value="ALL">Semua Kelas</option>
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

              <div className="min-[430px]:col-span-2 sm:col-span-1 w-full sm:w-auto">
                <label htmlFor="sch-filter-search" className="block text-[11px] font-semibold text-slate-600 mb-1">
                  Cari Jadwal
                </label>
                <div className="relative">
                  <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
                  <input
                    id="sch-filter-search"
                    type="text"
                    value={searchQuery}
                    onChange={(e) => setSearchQuery(e.target.value)}
                    placeholder="Cari mapel / guru..."
                    className="pl-9 pr-3 py-2 text-xs sm:text-sm border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600 w-full sm:w-52"
                  />
                </div>
              </div>
            </div>
          </div>

          <div className="flex flex-wrap items-center justify-between gap-2 pt-2 border-t border-slate-100">
            <span className="text-xs text-slate-500">
              {selectedIds.size > 0
                ? `${selectedIds.size} jadwal dipilih`
                : 'Centang baris untuk ekspor selektif / hapus massal'}
            </span>
            <TableExportToolbar
              selectedCount={caps.canManageSchedules ? selectedIds.size : 0}
              onDeleteSelected={caps.canManageSchedules ? handleBulkDelete : undefined}
              onDownloadTemplate={caps.canManageSchedules ? handleDownloadTemplate : undefined}
              onExportXlsx={() => {
                const { headers, rows } = buildScheduleMatrix();
                exportRowsToXlsx('Jadwal Mengajar', headers, rows, `Jadwal_Mengajar_${getTodayISO()}.xlsx`);
                onToast('success', 'Jadwal mengajar berhasil diekspor ke XLSX.');
              }}
              onExportXls={() => {
                const { headers, rows } = buildScheduleMatrix();
                exportRowsToXls('Jadwal Mengajar', headers, rows, `Jadwal_Mengajar_${getTodayISO()}.xls`);
                onToast('success', 'Jadwal mengajar berhasil diekspor ke XLS.');
              }}
              onExportWord={(cfg) => {
                const { headers, rows } = buildScheduleMatrix();
                exportDatasetToWordDoc({
                  db,
                  title: 'JADWAL GURU MENGAJAR',
                  subtitle: `${settings.schoolName} · TA ${session.academicYear} · Semester ${session.semester}`,
                  headers,
                  rows,
                  filename: `Jadwal_Mengajar_${getTodayISO()}.doc`,
                  orientation: cfg.orientation,
                  paperSize: cfg.paperSize,
                });
                onToast('success', 'Dokumen Word (.doc) Jadwal Mengajar diunduh.');
              }}
              onExportPdf={(cfg) => {
                const { headers, rows } = buildScheduleMatrix();
                exportDatasetToPdf({
                  db,
                  title: 'JADWAL GURU MENGAJAR',
                  subtitle: `${settings.schoolName} · TA ${session.academicYear} · Semester ${session.semester}`,
                  headers,
                  rows,
                  filename: `Jadwal_Mengajar_${getTodayISO()}.pdf`,
                  orientation: cfg.orientation,
                  paperSize: cfg.paperSize,
                });
                onToast('success', 'Dokumen PDF Jadwal Mengajar diunduh.');
              }}
              onPrint={(cfg) => {
                const { headers, rows } = buildScheduleMatrix();
                printDatasetExact({
                  db,
                  title: 'JADWAL GURU MENGAJAR',
                  subtitle: `${settings.schoolName} · TA ${session.academicYear} · Semester ${session.semester}`,
                  headers,
                  rows,
                  orientation: cfg.orientation,
                  paperSize: cfg.paperSize,
                });
                onToast('info', 'Menyiapkan tampilan cetak jadwal mengajar...');
              }}
            />
          </div>
        </div>

        {/* Mobile Card View (< 768px) */}
        <div className="md:hidden">
          {activeSchedules.length === 0 ? (
            <div className="px-4 py-10 text-center text-sm text-slate-500">
              Belum ada jadwal mengajar yang sesuai filter dan lingkup peran Anda.
            </div>
          ) : (
            <div className="divide-y divide-slate-100">
              <div className="px-4 py-2.5 bg-slate-50 flex items-center justify-between gap-2">
                <label className="inline-flex items-center gap-2 text-xs font-semibold text-slate-700 cursor-pointer min-h-[36px]">
                  <input
                    type="checkbox"
                    checked={
                      activeSchedules.length > 0 &&
                      activeSchedules.every((s) => selectedIds.has(s.id))
                    }
                    onChange={toggleSelectAll}
                    aria-label="Pilih semua jadwal"
                    className="rounded border-slate-300 text-indigo-600 focus:ring-indigo-600 w-4 h-4"
                  />
                  <span>Pilih semua jadwal ({activeSchedules.length})</span>
                </label>
              </div>
              {activeSchedules.map((item, idx) => {
                const checked = selectedIds.has(item.id);
                const canJournalItem = caps.canWriteJournals && roleScope.canWriteJournalFor(item.className, item.subject);
                const special = isSpecialClass(item.className, settings.specialClassMemberships);
                return (
                  <div
                    key={item.id}
                    className={`p-4 space-y-3 transition-colors ${checked ? 'bg-indigo-50/40' : ''}`}
                  >
                    <div className="flex items-start justify-between gap-2.5">
                      <div className="flex items-start gap-2.5 min-w-0">
                        <input
                          type="checkbox"
                          checked={checked}
                          onChange={() => toggleSelectRow(item.id)}
                          aria-label={`Pilih jadwal ${item.className} ${item.subject}`}
                          className="mt-1 rounded border-slate-300 text-indigo-600 focus:ring-indigo-600 w-4 h-4 shrink-0"
                        />
                        <div className="min-w-0">
                          <div className="flex flex-wrap items-center gap-1.5">
                            <span className="text-[11px] font-bold text-slate-400 tabular-nums">#{idx + 1}</span>
                            <span className="px-2 py-0.5 rounded bg-slate-100 text-slate-800 text-[11px] font-bold">
                              {item.day}
                            </span>
                            <span className="px-2 py-0.5 rounded bg-indigo-50 text-indigo-700 text-[11px] font-bold font-mono-tabular">
                              Jam {item.jamKe}
                            </span>
                            <span className="text-[11px] font-mono-tabular text-slate-500">
                              {item.timeRange}
                            </span>
                          </div>
                          <p className="mt-1.5 text-sm font-bold text-slate-900">
                            {item.subject}
                          </p>
                          <p className="text-xs text-slate-600 mt-0.5">
                            {item.teacherName} {item.room ? `· Ruang ${item.room}` : ''}
                          </p>
                          {conflictLabelByScheduleId.has(item.id) && (
                            <p className="mt-1 text-[11px] font-semibold text-amber-800 inline-flex items-center gap-1">
                              <AlertTriangle className="w-3.5 h-3.5 shrink-0 text-amber-600" />
                              <span>{conflictLabelByScheduleId.get(item.id)}</span>
                            </p>
                          )}
                        </div>
                      </div>
                      <div className="flex flex-col items-end gap-1 shrink-0">
                        <span className="px-2.5 py-1 rounded-lg bg-indigo-50 text-indigo-700 text-xs font-bold">
                          {item.className}
                        </span>
                        {special && (
                          <span className="px-1.5 py-0.5 rounded bg-amber-50 border border-amber-200 text-amber-800 text-[10px] font-semibold">
                            Khusus
                          </span>
                        )}
                      </div>
                    </div>

                    {(caps.canManageSchedules || canJournalItem) && (
                      <div className="flex flex-wrap items-center gap-2 pt-1">
                        {canJournalItem && (
                          <button
                            type="button"
                            onClick={() => onCreateJournalFromSchedule(item)}
                            className="app-pressable flex-1 min-w-[110px] min-h-[44px] px-3 py-2 rounded-lg bg-indigo-50 border border-indigo-200 text-xs font-semibold text-indigo-700 hover:bg-indigo-100 inline-flex items-center justify-center gap-1.5"
                          >
                            <ClipboardPlus className="w-4 h-4 shrink-0" />
                            <span>Isi Jurnal</span>
                          </button>
                        )}
                        {caps.canManageSchedules && (caps.isAdmin || roleScope.isOwnSchedule(item)) && (
                          <>
                            <button
                              type="button"
                              onClick={() => handleEdit(item)}
                              className="app-pressable min-h-[44px] px-3.5 py-2 rounded-lg border border-slate-200 text-xs font-semibold text-slate-700 hover:bg-slate-100 inline-flex items-center justify-center gap-1.5"
                            >
                              <Pencil className="w-4 h-4 shrink-0" />
                              <span>Edit</span>
                            </button>
                            <button
                              type="button"
                              onClick={() => handleDelete(item)}
                              className="app-pressable min-h-[44px] px-3.5 py-2 rounded-lg border border-rose-200 text-xs font-semibold text-rose-700 bg-rose-50/60 hover:bg-rose-100 inline-flex items-center justify-center gap-1.5"
                            >
                              <Trash2 className="w-4 h-4 shrink-0" />
                              <span>Hapus</span>
                            </button>
                          </>
                        )}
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
                <th className="px-3 py-3 w-10 text-center">
                  <input
                    type="checkbox"
                    checked={
                      activeSchedules.length > 0 &&
                      activeSchedules.every((s) => selectedIds.has(s.id))
                    }
                    onChange={toggleSelectAll}
                    aria-label="Pilih semua jadwal"
                    className="rounded border-slate-300 text-indigo-600 focus:ring-indigo-600"
                  />
                </th>
                <th className="px-3 py-3 w-10 text-center">No</th>
                <th className="px-4 py-3 whitespace-nowrap">Hari</th>
                <th className="px-4 py-3 whitespace-nowrap">Jam / Waktu</th>
                <th className="px-4 py-3 whitespace-nowrap">Kelas</th>
                <th className="px-4 py-3 whitespace-nowrap">Mata Pelajaran</th>
                <th className="px-4 py-3 min-w-[180px]">Guru Pengampu</th>
                <th className="px-4 py-3 whitespace-nowrap">Ruang</th>
                {(caps.canManageSchedules || caps.canWriteJournals) && (
                  <th className="px-4 py-3 whitespace-nowrap text-right">Aksi</th>
                )}
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 text-slate-700">
              {activeSchedules.length === 0 ? (
                <tr>
                  <td colSpan={caps.canManageSchedules || caps.canWriteJournals ? 9 : 8} className="px-4 py-10 text-center text-sm text-slate-500">
                    Belum ada jadwal mengajar yang sesuai filter dan lingkup peran Anda.
                  </td>
                </tr>
              ) : (
                activeSchedules.map((item, idx) => {
                  const checked = selectedIds.has(item.id);
                  const canJournalItem = caps.canWriteJournals && roleScope.canWriteJournalFor(item.className, item.subject);
                  return (
                    <tr
                      key={item.id}
                      className={`hover:bg-slate-50/80 transition-colors ${checked ? 'bg-indigo-50/40' : ''}`}
                    >
                      <td className="px-3 py-3 text-center">
                        <input
                          type="checkbox"
                          checked={checked}
                          onChange={() => toggleSelectRow(item.id)}
                          aria-label={`Pilih jadwal ${item.className} ${item.subject}`}
                          className="rounded border-slate-300 text-indigo-600 focus:ring-indigo-600"
                        />
                      </td>
                      <td className="px-3 py-3 text-center text-xs text-slate-500 tabular-nums">
                        {idx + 1}
                      </td>
                      <td className="px-4 py-3 font-semibold text-slate-900 whitespace-nowrap">
                        {item.day}
                      </td>
                      <td className="px-4 py-3 whitespace-nowrap">
                        <p className="font-mono-tabular text-xs font-semibold text-slate-900">
                          Jam {item.jamKe}
                        </p>
                        <p className="text-xs text-slate-500 font-mono-tabular">{item.timeRange}</p>
                        {conflictLabelByScheduleId.has(item.id) && (
                          <p
                            title={conflictLabelByScheduleId.get(item.id)}
                            className="mt-0.5 text-[11px] font-semibold text-amber-700 inline-flex items-center gap-1"
                          >
                            <AlertTriangle className="w-3 h-3 shrink-0" />
                            <span>Bentrok</span>
                          </p>
                        )}
                      </td>
                      <td className="px-4 py-3 font-semibold text-indigo-700 whitespace-nowrap">
                        <span>{item.className}</span>
                        {isSpecialClass(item.className, settings.specialClassMemberships) && (
                          <span className="ml-1.5 inline-block px-1.5 py-0.5 rounded bg-amber-50 border border-amber-200 text-amber-800 text-[10px] font-semibold">
                            Khusus
                          </span>
                        )}
                      </td>
                      <td className="px-4 py-3 whitespace-nowrap text-slate-800">{item.subject}</td>
                      <td className="px-4 py-3 whitespace-nowrap">{item.teacherName}</td>
                      <td className="px-4 py-3 whitespace-nowrap text-xs text-slate-600">
                        {item.room}
                      </td>
                      {(caps.canManageSchedules || caps.canWriteJournals) && (
                        <td className="px-4 py-3 whitespace-nowrap text-right">
                          <div className="inline-flex items-center gap-1.5">
                            {canJournalItem && (
                              <button
                                type="button"
                                onClick={() => onCreateJournalFromSchedule(item)}
                                className="px-2.5 py-1.5 rounded-md bg-indigo-50 border border-indigo-200 text-xs font-semibold text-indigo-700 hover:bg-indigo-100 inline-flex items-center gap-1"
                                title="Isi Jurnal & Presensi dari jadwal ini"
                              >
                                <ClipboardPlus className="w-3.5 h-3.5" />
                                Isi Jurnal
                              </button>
                            )}
                            {caps.canManageSchedules && (caps.isAdmin || roleScope.isOwnSchedule(item)) && (
                              <>
                                <button
                                  type="button"
                                  onClick={() => handleEdit(item)}
                                  className="px-2.5 py-1.5 rounded-md border border-slate-200 text-xs font-medium text-slate-700 hover:bg-slate-100 inline-flex items-center gap-1"
                                >
                                  <Pencil className="w-3.5 h-3.5" />
                                  Edit
                                </button>
                                <button
                                  type="button"
                                  onClick={() => handleDelete(item)}
                                  className="px-2.5 py-1.5 rounded-md border border-rose-200 text-xs font-medium text-rose-700 bg-rose-50/60 hover:bg-rose-100 inline-flex items-center gap-1"
                                >
                                  <Trash2 className="w-3.5 h-3.5" />
                                  Hapus
                                </button>
                              </>
                            )}
                          </div>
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

      <FormModal
        open={formModalOpen}
        title={editingId ? 'Edit Jadwal Guru Mengajar' : 'Tambah Jadwal Guru Mengajar'}
        subtitle={`Atur jadwal mingguan KBM untuk Tahun Ajaran ${session.academicYear} · Semester ${session.semester}`}
        maxWidthClass="max-w-4xl"
        onClose={() => {
          clearFormDraft(draftStorageKey);
          setFormModalOpen(false);
          resetForm();
        }}
      >
        <form onSubmit={handleSubmit} className="p-5 space-y-4">
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
            <div>
              <label htmlFor="sch-day" className="block text-xs font-semibold text-slate-700 mb-1.5">
                Hari
              </label>
              <select
                id="sch-day"
                value={day}
                onChange={(e) => {
                  const nextDay = e.target.value as DayOfWeek | '';
                  setDay(nextDay);
                  if (!timeManuallyEdited) {
                    const nextTime = resolveSchoolTimeRange(
                      jamKe,
                      nextDay,
                      settings.lessonPeriodSlots
                    );
                    if (nextTime) setTimeRange(nextTime);
                  }
                }}
                className="w-full px-3 py-2 text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
              >
                <option value="">--Pilih Hari--</option>
                {DAYS_OF_WEEK.map((d) => (
                  <option key={d} value={d}>
                    {d}
                  </option>
                ))}
              </select>
            </div>

            <div>
              <label htmlFor="sch-jam" className="block text-xs font-semibold text-slate-700 mb-1.5">
                Jam Ke-
              </label>
              <JamKeSelect
                id="sch-jam"
                value={jamKe}
                onChange={(nextJam) => {
                  setJamKe(nextJam);
                  if (!timeManuallyEdited) {
                    const nextTime = resolveSchoolTimeRange(
                      nextJam,
                      day,
                      settings.lessonPeriodSlots
                    );
                    if (nextTime) setTimeRange(nextTime);
                  }
                }}
                extraOptions={schedules.map((s) => s.jamKe)}
                periodTimeLabels={periodTimeLabels}
                className="font-mono-tabular"
              />
            </div>

            <div>
              <div className="flex items-center justify-between gap-2 mb-1.5">
                <label htmlFor="sch-time" className="block text-xs font-semibold text-slate-700">
                  Rentang Waktu
                </label>
                {resolvedSchoolTime && resolvedSchoolTime !== timeRange && (
                  <button
                    type="button"
                    onClick={() => {
                      setTimeRange(resolvedSchoolTime);
                      setTimeManuallyEdited(false);
                    }}
                    className="text-[11px] font-semibold text-indigo-600 hover:underline whitespace-nowrap"
                  >
                    Pakai Jam Sekolah
                  </button>
                )}
              </div>
              <input
                id="sch-time"
                type="text"
                value={timeRange}
                onChange={(e) => {
                  setTimeRange(e.target.value);
                  setTimeManuallyEdited(true);
                }}
                placeholder="07:00 - 08:30"
                className="w-full px-3 py-2 text-sm font-mono-tabular border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600"
              />
            </div>

            <div>
              <label htmlFor="sch-class" className="block text-xs font-semibold text-slate-700 mb-1.5">
                Kelas
              </label>
              <select
                id="sch-class"
                value={className}
                onChange={(e) => {
                  const nextCls = e.target.value;
                  setClassName(nextCls);
                  setSubject(resolveScheduleSubjectFor(nextCls, teacherName, subject));
                }}
                className="w-full px-3 py-2 text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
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
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
            <div>
              <label htmlFor="sch-subject" className="block text-xs font-semibold text-slate-700 mb-1.5">
                Mata Pelajaran
              </label>
              <select
                id="sch-subject"
                value={subject}
                onChange={(e) => setSubject(e.target.value)}
                className="w-full px-3 py-2 text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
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
              <label htmlFor="sch-teacher" className="block text-xs font-semibold text-slate-700 mb-1.5">
                Guru Pengampu
              </label>
              <input
                id="sch-teacher"
                list="schedule-teacher-list"
                value={teacherName}
                disabled={caps.isGuruMapel}
                onChange={(e) => {
                  const val = e.target.value;
                  setTeacherName(val);
                  const matched = teachers.find(
                    (t) => t.name.trim().toLowerCase() === val.trim().toLowerCase()
                  );
                  if (matched) {
                    if (className) {
                      const { matchedSubjects, autoSubject } = resolveSubjectsForClassAndTeacher({
                        className,
                        teachers,
                        activeTeacher: matched,
                        schedules,
                        academicYear: session.academicYear,
                        semester: session.semester,
                        teacherNames: [matched.name],
                        availableSubjects: subjectOptions,
                      });
                      if (autoSubject) {
                        setSubject(autoSubject);
                      } else if (matchedSubjects.length > 1) {
                        setSubject('');
                      }
                    } else if (!subject) {
                      const teachSubjs = getTeacherSubjects(matched).filter(
                        (s) => !isNonTeachingSubjectLabel(s)
                      );
                      if (teachSubjs.length === 1) {
                        setSubject(teachSubjs[0]);
                      }
                    }
                  }
                }}
                placeholder="Nama guru pengampu"
                className="w-full px-3 py-2 text-sm border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600 disabled:bg-slate-50 disabled:text-slate-600"
              />
              <datalist id="schedule-teacher-list">
                {teacherOptions.map((t) => (
                  <option key={t} value={t} />
                ))}
              </datalist>
              {matchedFormTeacher && (
                <p className="mt-1 text-[11px] text-indigo-700 leading-snug">
                  Data Guru:{' '}
                  <span className="font-medium">
                    {formatTeacherAssignmentsSummary(
                      matchedFormTeacher,
                      settings.specialClassMemberships
                    )}
                  </span>
                </p>
              )}
            </div>

            <div>
              <label htmlFor="sch-room" className="block text-xs font-semibold text-slate-700 mb-1.5">
                Ruang / Lab
              </label>
              <input
                id="sch-room"
                type="text"
                value={room}
                onChange={(e) => setRoom(e.target.value)}
                placeholder="Contoh: Ruang X-A / Lab 1"
                className="w-full px-3 py-2 text-sm border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600"
              />
            </div>

            <div>
              <label htmlFor="sch-notes" className="block text-xs font-semibold text-slate-700 mb-1.5">
                Catatan
              </label>
              <input
                id="sch-notes"
                type="text"
                value={notes}
                onChange={(e) => setNotes(e.target.value)}
                placeholder="Opsional..."
                className="w-full px-3 py-2 text-sm border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600"
              />
            </div>
          </div>

          {formConflicts.length > 0 && (
            <div
              role="alert"
              className="rounded-xl border border-amber-300 bg-amber-50/90 px-4 py-3 text-xs text-amber-950 space-y-1.5"
            >
              <div className="flex items-center gap-2 font-bold text-amber-900">
                <AlertTriangle className="w-4 h-4 text-amber-600 shrink-0" />
                <span>
                  Terdeteksi {formConflicts.length} Bentrok Jadwal Otomatis ({day})
                </span>
              </div>
              <ul className="space-y-1 pl-6 list-disc text-amber-900">
                {formConflicts.map((c) => {
                  const badge =
                    c.conflictType === 'both'
                      ? 'Guru & Kelas sama'
                      : c.conflictType === 'teacher'
                      ? 'Guru sama bentrok jam'
                      : 'Kelas sama sudah terisi';
                  return (
                    <li key={`${c.existingSchedule.id}-${c.conflictType}`}>
                      <span className="font-semibold">{badge}:</span>{' '}
                      <span className="font-mono-tabular">
                        Jam ke-{c.overlappingPeriods.join(', ')}
                      </span>{' '}
                      · {c.existingSchedule.className} · {c.existingSchedule.subject} ·{' '}
                      {c.existingSchedule.teacherName}
                      {c.existingSchedule.timeRange ? ` (${c.existingSchedule.timeRange})` : ''}
                    </li>
                  );
                })}
              </ul>
            </div>
          )}

          <div className="flex flex-col-reverse sm:flex-row sm:justify-end gap-2 pt-2 border-t border-slate-100">
            <button
              type="button"
              onClick={() => {
                clearFormDraft(draftStorageKey);
                resetForm();
                setFormModalOpen(false);
              }}
              className="app-pressable min-h-[44px] sm:min-h-0 px-4 py-2 rounded-lg border border-slate-200 text-sm font-medium text-slate-700 hover:bg-slate-50 w-full sm:w-auto justify-center"
            >
              Batal
            </button>
            <button
              type="button"
              onClick={resetForm}
              className="app-pressable min-h-[44px] sm:min-h-0 px-4 py-2 rounded-lg border border-slate-200 text-sm font-medium text-slate-700 hover:bg-slate-50 w-full sm:w-auto justify-center"
            >
              Reset
            </button>
            <button
              type="submit"
              className="app-pressable min-h-[44px] sm:min-h-0 px-5 py-2 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white text-sm font-semibold transition-colors inline-flex items-center justify-center gap-2 w-full sm:w-auto"
            >
              <Plus className="w-4 h-4" />
              {editingId ? 'Simpan Perubahan' : 'Tambahkan Jadwal'}
            </button>
          </div>
        </form>
      </FormModal>

      <FormModal
        open={importModalOpen}
        title="Impor Jadwal Mengajar (Excel / CSV / Tempel)"
        subtitle="Urutan kolom: Hari, Jam Ke, Waktu, Kelas, Mata Pelajaran, Guru Pengampu, Ruang, Keterangan"
        maxWidthClass="max-w-2xl"
        onClose={() => setImportModalOpen(false)}
      >
        <div className="p-4 sm:p-5 space-y-4">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <button
              type="button"
              onClick={handleDownloadTemplate}
              className="app-pressable min-h-[44px] sm:min-h-0 px-3 py-2 sm:py-1.5 rounded-lg border border-slate-200 bg-white hover:bg-slate-50 text-xs font-semibold text-slate-700"
            >
              Unduh Template Excel (.xlsx)
            </button>
            <div>
              <input
                ref={fileInputRef}
                type="file"
                accept=".xlsx,.xls,.csv"
                onChange={handleImportFile}
                className="hidden"
                id="schedule-file-upload"
              />
              <label
                htmlFor="schedule-file-upload"
                className="app-pressable cursor-pointer min-h-[44px] sm:min-h-0 px-3 py-2 sm:py-1.5 rounded-lg border border-indigo-200 bg-indigo-50 hover:bg-indigo-100 text-xs font-semibold text-indigo-700 inline-flex items-center gap-1.5"
              >
                <Upload className="w-3.5 h-3.5" />
                Unggah File Excel / CSV
              </label>
            </div>
          </div>

          <textarea
            rows={4}
            value={pasteText}
            onChange={(e) => setPasteText(e.target.value)}
            placeholder="Tempel baris jadwal dari Excel (Tab / CSV)..."
            className="w-full px-3 py-2 text-xs font-mono-tabular border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600"
          />

          <div className="flex flex-col-reverse sm:flex-row sm:justify-end gap-2 pt-2 border-t border-slate-100">
            <button
              type="button"
              onClick={() => setImportModalOpen(false)}
              className="app-pressable min-h-[44px] sm:min-h-0 px-4 py-2 rounded-lg border border-slate-200 text-sm font-medium text-slate-700 hover:bg-slate-50 w-full sm:w-auto justify-center"
            >
              Batal
            </button>
            <button
              type="button"
              onClick={handleImportPaste}
              className="app-pressable min-h-[44px] sm:min-h-0 px-4 py-2 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white text-sm font-semibold inline-flex items-center justify-center gap-1.5 w-full sm:w-auto"
            >
              <Plus className="w-4 h-4" />
              Proses Impor
            </button>
          </div>
        </div>
      </FormModal>
    </div>
  );
}
